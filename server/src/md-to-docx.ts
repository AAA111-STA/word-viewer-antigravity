import JSZip from 'jszip';
import { latexToOmmlBlockParagraph, latexToOmmlInline } from './latex-to-omml.js';

export type DocxPreset = 'academic' | 'business' | 'minimal';

export interface MarkdownToDocxOptions {
  markdown: string;
  title?: string;
  author?: string;
  preset?: DocxPreset;
}

function escXml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

interface PresetTheme {
  bodyAsciiFont: string;
  bodyEastAsiaFont: string;
  headingColor: string;
  titleColor: string;
  accentColor: string;
  threeLineTable: boolean;
  tableHeaderFill?: string;
}

const PRESET_THEMES: Record<DocxPreset, PresetTheme> = {
  academic: {
    bodyAsciiFont: 'Times New Roman',
    bodyEastAsiaFont: '宋体',
    headingColor: '0F172A',
    titleColor: '0F172A',
    accentColor: '1D4ED8',
    threeLineTable: true,
  },
  business: {
    bodyAsciiFont: 'Calibri',
    bodyEastAsiaFont: 'Microsoft YaHei',
    headingColor: '1D4ED8',
    titleColor: '0F172A',
    accentColor: '2563EB',
    threeLineTable: false,
    tableHeaderFill: 'EFF6FF',
  },
  minimal: {
    bodyAsciiFont: 'Calibri',
    bodyEastAsiaFont: 'Microsoft YaHei',
    headingColor: '1F2937',
    titleColor: '111827',
    accentColor: '4B5563',
    threeLineTable: false,
    tableHeaderFill: 'F3F4F6',
  },
};

function renderRun(
  text: string,
  opts?: { bold?: boolean; italic?: boolean; strike?: boolean; code?: boolean; color?: string; sz?: number }
): string {
  if (!text) return '';
  const rPrParts: string[] = [];
  if (opts?.code) {
    rPrParts.push('<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="Microsoft YaHei"/>');
    rPrParts.push('<w:shd w:val="clear" w:fill="F1F5F9"/>');
    rPrParts.push('<w:color w:val="B91C1C"/>');
    rPrParts.push('<w:sz w:val="19"/>');
  } else {
    if (opts?.bold) rPrParts.push('<w:b/>');
    if (opts?.italic) rPrParts.push('<w:i/>');
    if (opts?.strike) rPrParts.push('<w:strike/>');
    if (opts?.color) rPrParts.push(`<w:color w:val="${opts.color}"/>`);
    if (opts?.sz) rPrParts.push(`<w:sz w:val="${opts.sz}"/>`);
  }
  const rPr = rPrParts.length ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';
  return `<w:r>${rPr}<w:t xml:space="preserve">${escXml(text)}</w:t></w:r>`;
}

/**
 * Parses inline markdown (bold, italic, inline code, links, strikethrough, inline $...$ / \(...\) math).
 */
function renderInlineMarkdown(line: string, defaultBold = false): string {
  const tokens: string[] = [];
  let rest = line;

  // Ordered pattern matching inline math, code, bold, italic, strike, link
  const tokenRe =
    /(\$\$(.+?)\$\$|\$([^$\n]+?)\$|\\\((.+?)\\\)|`([^`]+?)`|\*\*(.+?)\*\*|__(.+?)__|~~(.+?)~~|\*([^*\n]+?)\*|\[([^\]]+)\]\(([^)]+)\))/;

  while (rest.length > 0) {
    const m = tokenRe.exec(rest);
    if (!m) {
      tokens.push(renderRun(rest, { bold: defaultBold }));
      break;
    }
    if (m.index > 0) {
      tokens.push(renderRun(rest.slice(0, m.index), { bold: defaultBold }));
    }

    if (m[2] !== undefined) {
      tokens.push(latexToOmmlInline(m[2]));
    } else if (m[3] !== undefined) {
      tokens.push(latexToOmmlInline(m[3]));
    } else if (m[4] !== undefined) {
      tokens.push(latexToOmmlInline(m[4]));
    } else if (m[5] !== undefined) {
      tokens.push(renderRun(m[5], { code: true }));
    } else if (m[6] !== undefined || m[7] !== undefined) {
      tokens.push(renderRun(m[6] ?? m[7], { bold: true }));
    } else if (m[8] !== undefined) {
      tokens.push(renderRun(m[8], { strike: true, bold: defaultBold }));
    } else if (m[9] !== undefined) {
      tokens.push(renderRun(m[9], { italic: true, bold: defaultBold }));
    } else if (m[10] !== undefined) {
      tokens.push(renderRun(m[10], { color: '1D4ED8', bold: defaultBold }));
    }

    rest = rest.slice(m.index + m[0].length);
  }

  return tokens.join('');
}

function parseTableRow(line: string): string[] {
  let trimmed = line.trim();
  if (trimmed.startsWith('|')) trimmed = trimmed.slice(1);
  if (trimmed.endsWith('|')) trimmed = trimmed.slice(0, -1);
  return trimmed.split('|').map((c) => c.trim());
}

function isTableSeparator(line: string): boolean {
  const cells = parseTableRow(line);
  return cells.length > 0 && cells.every((c) => /^:?-{2,}:?$/.test(c));
}

function renderTableXml(headerCells: string[], bodyRows: string[][], theme: PresetTheme): string {
  const colCount = Math.max(headerCells.length, ...bodyRows.map((r) => r.length), 1);
  const tblBorders = theme.threeLineTable
    ? `<w:tblBorders>
        <w:top w:val="single" w:sz="12" w:color="0F172A"/>
        <w:bottom w:val="single" w:sz="12" w:color="0F172A"/>
        <w:left w:val="none"/>
        <w:right w:val="none"/>
        <w:insideH w:val="none"/>
        <w:insideV w:val="none"/>
      </w:tblBorders>`
    : `<w:tblBorders>
        <w:top w:val="single" w:sz="8" w:color="CBD5E1"/>
        <w:bottom w:val="single" w:sz="8" w:color="CBD5E1"/>
        <w:left w:val="single" w:sz="4" w:color="E2E8F0"/>
        <w:right w:val="single" w:sz="4" w:color="E2E8F0"/>
        <w:insideH w:val="single" w:sz="4" w:color="E2E8F0"/>
        <w:insideV w:val="single" w:sz="4" w:color="E2E8F0"/>
      </w:tblBorders>`;

  const renderRow = (cells: string[], isHeader: boolean) => {
    const padded = Array.from({ length: colCount }, (_, i) => cells[i] ?? '');
    const tcs = padded
      .map((cellText) => {
        const tcPrParts: string[] = [];
        if (isHeader && theme.threeLineTable) {
          tcPrParts.push(
            '<w:tcBorders><w:bottom w:val="single" w:sz="6" w:color="0F172A"/></w:tcBorders>'
          );
        }
        if (isHeader && theme.tableHeaderFill) {
          tcPrParts.push(`<w:shd w:val="clear" w:fill="${theme.tableHeaderFill}"/>`);
        }
        const tcPr = tcPrParts.length ? `<w:tcPr>${tcPrParts.join('')}</w:tcPr>` : '';
        return `<w:tc>${tcPr}<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="40" w:after="40"/></w:pPr>${renderInlineMarkdown(cellText, isHeader)}</w:p></w:tc>`;
      })
      .join('');
    return `<w:tr>${tcs}</w:tr>`;
  };

  const rowsXml = [
    renderRow(headerCells, true),
    ...bodyRows.map((r) => renderRow(r, false)),
  ].join('');

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="9000" w:type="dxa"/>
      <w:jc w:val="center"/>
      ${tblBorders}
      <w:tblCellMar>
        <w:top w:w="60" w:type="dxa"/>
        <w:bottom w:w="60" w:type="dxa"/>
        <w:left w:w="100" w:type="dxa"/>
        <w:right w:w="100" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
    ${rowsXml}
  </w:tbl><w:p><w:pPr><w:spacing w:before="0" w:after="80"/></w:pPr></w:p>`;
}

export async function markdownToDocxBuffer(options: MarkdownToDocxOptions): Promise<Buffer> {
  const preset: DocxPreset = options.preset ?? 'academic';
  const theme = PRESET_THEMES[preset];
  const lines = options.markdown.replace(/\r\n/g, '\n').split('\n');
  const bodyXmlParts: string[] = [];

  if (options.title && options.title.trim()) {
    const firstNonEmpty = lines.find((l) => l.trim().length > 0) ?? '';
    if (!firstNonEmpty.startsWith('# ')) {
      bodyXmlParts.push(
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/></w:pPr>${renderRun(options.title.trim(), { bold: true })}</w:p>`
      );
    }
  }

  let i = 0;
  while (i < lines.length) {
    const raw = lines[i];
    const trimmed = raw.trim();

    if (!trimmed) {
      i++;
      continue;
    }

    // Horizontal rule
    if (/^(-{3,}|\*{3,}|_{3,})$/.test(trimmed)) {
      bodyXmlParts.push(
        '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:color="CBD5E1"/></w:pBdr><w:spacing w:before="120" w:after="120"/></w:pPr></w:p>'
      );
      i++;
      continue;
    }

    // Fenced code block
    if (trimmed.startsWith('```')) {
      const codeLines: string[] = [];
      i++;
      while (i < lines.length && !lines[i].trim().startsWith('```')) {
        codeLines.push(lines[i]);
        i++;
      }
      if (i < lines.length) i++;
      const codeRuns = codeLines
        .map((cl, idx) =>
          (idx > 0 ? '<w:r><w:br/></w:r>' : '') +
          `<w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="Microsoft YaHei"/><w:sz w:val="18"/><w:color w:val="1E293B"/></w:rPr><w:t xml:space="preserve">${escXml(cl || ' ')}</w:t></w:r>`
        )
        .join('');
      bodyXmlParts.push(
        `<w:p><w:pPr><w:shd w:val="clear" w:fill="F8FAFC"/><w:pBdr><w:left w:val="single" w:sz="12" w:color="CBD5E1"/><w:top w:val="single" w:sz="4" w:color="E2E8F0"/><w:bottom w:val="single" w:sz="4" w:color="E2E8F0"/><w:right w:val="single" w:sz="4" w:color="E2E8F0"/></w:pBdr><w:ind w:left="240" w:right="240"/><w:spacing w:before="100" w:after="120" w:line="260" w:lineRule="auto"/></w:pPr>${codeRuns}</w:p>`
      );
      continue;
    }

    // Display math block: $$...$$ or \[...\]
    if (trimmed.startsWith('$$') || trimmed.startsWith('\\[')) {
      const isBracket = trimmed.startsWith('\\[');
      const endDelim = isBracket ? '\\]' : '$$';
      let mathContent = '';
      if (trimmed.length > 2 && trimmed.endsWith(endDelim)) {
        mathContent = trimmed.slice(2, -2).trim();
        i++;
      } else {
        const mathLines: string[] = [];
        const afterOpen = trimmed.slice(2).trim();
        if (afterOpen) mathLines.push(afterOpen);
        i++;
        while (i < lines.length) {
          const cur = lines[i].trim();
          if (cur.endsWith(endDelim)) {
            const beforeClose = cur.slice(0, -2).trim();
            if (beforeClose) mathLines.push(beforeClose);
            i++;
            break;
          }
          mathLines.push(cur);
          i++;
        }
        mathContent = mathLines.join(' ');
      }
      const { ommlXml, tagNumber } = latexToOmmlBlockParagraph(mathContent);
      const tagXml = tagNumber
        ? renderRun(`          (${tagNumber})`, { color: '475569', sz: 20 })
        : '';
      bodyXmlParts.push(
        `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="120"/></w:pPr>${ommlXml}${tagXml}</w:p>`
      );
      continue;
    }

    // Heading (# .. ######)
    const headingMatch = /^(#{1,6})\s+(.+)$/.exec(trimmed);
    if (headingMatch) {
      const level = headingMatch[1].length;
      const text = headingMatch[2].replace(/\s+#+\s*$/, '').trim();
      bodyXmlParts.push(
        `<w:p><w:pPr><w:pStyle w:val="Heading${level}"/></w:pPr>${renderInlineMarkdown(text)}</w:p>`
      );
      i++;
      continue;
    }

    // GFM Table
    if (trimmed.includes('|') && i + 1 < lines.length && isTableSeparator(lines[i + 1])) {
      const header = parseTableRow(trimmed);
      i += 2;
      const rows: string[][] = [];
      while (i < lines.length && lines[i].trim().includes('|') && lines[i].trim() !== '') {
        rows.push(parseTableRow(lines[i]));
        i++;
      }
      bodyXmlParts.push(renderTableXml(header, rows, theme));
      continue;
    }

    // Blockquote (> ...)
    if (trimmed.startsWith('>')) {
      const quoteLines: string[] = [];
      while (i < lines.length && lines[i].trim().startsWith('>')) {
        quoteLines.push(lines[i].trim().replace(/^>\s?/, ''));
        i++;
      }
      const text = quoteLines.join(' ');
      bodyXmlParts.push(
        `<w:p><w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:color="${theme.accentColor}"/></w:pBdr><w:shd w:val="clear" w:fill="F8FAFC"/><w:ind w:left="360" w:right="180"/><w:spacing w:before="80" w:after="100"/></w:pPr>${renderInlineMarkdown(text)}</w:p>`
      );
      continue;
    }

    // Unordered list (- / * / +)
    const ulMatch = /^(\s*)[-*+]\s+(.+)$/.exec(raw);
    if (ulMatch) {
      const indentLevel = Math.min(4, Math.floor(ulMatch[1].length / 2));
      const leftTwips = 360 + indentLevel * 320;
      const bullet = indentLevel === 0 ? '•  ' : '◦  ';
      bodyXmlParts.push(
        `<w:p><w:pPr><w:ind w:left="${leftTwips}" w:hanging="220"/><w:spacing w:before="30" w:after="50"/></w:pPr>${renderRun(bullet, { bold: true, color: theme.accentColor })}${renderInlineMarkdown(ulMatch[2])}</w:p>`
      );
      i++;
      continue;
    }

    // Ordered list (1. / 2.)
    const olMatch = /^(\s*)(\d+)\.\s+(.+)$/.exec(raw);
    if (olMatch) {
      const indentLevel = Math.min(4, Math.floor(olMatch[1].length / 2));
      const leftTwips = 360 + indentLevel * 320;
      bodyXmlParts.push(
        `<w:p><w:pPr><w:ind w:left="${leftTwips}" w:hanging="280"/><w:spacing w:before="30" w:after="50"/></w:pPr>${renderRun(`${olMatch[2]}. `, { bold: true })}${renderInlineMarkdown(olMatch[3])}</w:p>`
      );
      i++;
      continue;
    }

    // Normal paragraph (coalesce consecutive non-block lines)
    const paraLines: string[] = [trimmed];
    i++;
    while (i < lines.length) {
      const next = lines[i].trim();
      if (
        !next ||
        next.startsWith('#') ||
        next.startsWith('```') ||
        next.startsWith('$$') ||
        next.startsWith('\\[') ||
        next.startsWith('>') ||
        /^[-*+]\s+/.test(next) ||
        /^\d+\.\s+/.test(next) ||
        /^(-{3,}|\*{3,}|_{3,})$/.test(next) ||
        (next.includes('|') && i + 1 < lines.length && isTableSeparator(lines[i + 1]))
      ) {
        break;
      }
      paraLines.push(next);
      i++;
    }
    const merged = paraLines.join(' ');
    bodyXmlParts.push(
      `<w:p><w:pPr><w:spacing w:before="40" w:after="100" w:line="340" w:lineRule="auto"/></w:pPr>${renderInlineMarkdown(merged)}</w:p>`
    );
  }

  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`
  );

  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
  );

  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr><w:spacing w:line="340" w:lineRule="auto" w:after="100"/></w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="${theme.bodyAsciiFont}" w:hAnsi="${theme.bodyAsciiFont}" w:eastAsia="${theme.bodyEastAsiaFont}"/>
      <w:color w:val="1E293B"/>
      <w:sz w:val="21"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:spacing w:before="180" w:after="160"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="${theme.titleColor}"/><w:sz w:val="34"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:pPr><w:spacing w:before="240" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="${theme.headingColor}"/><w:sz w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:pPr><w:spacing w:before="180" w:after="80"/><w:outlineLvl w:val="2"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="334155"/><w:sz w:val="24"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading4">
    <w:name w:val="heading 4"/>
    <w:pPr><w:spacing w:before="140" w:after="60"/><w:outlineLvl w:val="3"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="475569"/><w:sz w:val="22"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading5">
    <w:name w:val="heading 5"/>
    <w:pPr><w:spacing w:before="120" w:after="40"/><w:outlineLvl w:val="4"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="475569"/><w:sz w:val="21"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading6">
    <w:name w:val="heading 6"/>
    <w:pPr><w:spacing w:before="100" w:after="40"/><w:outlineLvl w:val="5"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="64748B"/><w:sz w:val="20"/></w:rPr>
  </w:style>
</w:styles>`
  );

  const nowIso = new Date().toISOString();
  zip.file(
    'docProps/core.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
  xmlns:dc="http://purl.org/dc/elements/1.1/"
  xmlns:dcterms="http://purl.org/dc/terms/"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${escXml(options.title || 'Untitled Document')}</dc:title>
  <dc:creator>${escXml(options.author || 'Word Viewer for Antigravity')}</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>
</cp:coreProperties>`
  );

  zip.file(
    'docProps/app.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Word Viewer for Antigravity</Application>
</Properties>`
  );

  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <w:body>
    ${bodyXmlParts.join('\n    ')}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>`
  );

  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
