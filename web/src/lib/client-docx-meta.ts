import JSZip from 'jszip';
import type {
  DocComment,
  DocProperties,
  DocRevision,
  DocSummary,
  OutlineItem,
} from '../types';

function decodeXmlEntities(input: string): string {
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

function getAttr(tag: string, attrName: string): string | undefined {
  const escaped = attrName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`\\b${escaped}="([^"]*)"`, 'i');
  const m = re.exec(tag);
  return m ? decodeXmlEntities(m[1]) : undefined;
}

function extractTagText(xml: string, tagName: string): string | undefined {
  const escaped = tagName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`<${escaped}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/${escaped}>`, 'i');
  const m = re.exec(xml);
  if (!m) return undefined;
  const cleaned = decodeXmlEntities(m[1].replace(/<[^>]+>/g, '')).trim();
  return cleaned || undefined;
}

function extractVisibleText(xmlFragment: string): string {
  const withoutDeleted = xmlFragment.replace(/<w:del\b[^>]*>[\s\S]*?<\/w:del>/g, '');
  const parts: string[] = [];
  const tokenRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\s*\/>|<w:br(?:\s[^>]*)?\/>/g;
  let match: RegExpExecArray | null;
  while ((match = tokenRe.exec(withoutDeleted)) !== null) {
    if (match[1] !== undefined) parts.push(decodeXmlEntities(match[1]));
    else if (match[0].startsWith('<w:tab')) parts.push('\t');
    else parts.push('\n');
  }
  return parts.join('');
}

function extractAnyText(xmlFragment: string): string {
  const parts: string[] = [];
  const tokenRe = /<w:(?:t|delText)(?:\s[^>]*)?>([\s\S]*?)<\/w:(?:t|delText)>|<w:tab\s*\/>|<w:br(?:\s[^>]*)?\/>/g;
  let match: RegExpExecArray | null;
  while ((match = tokenRe.exec(xmlFragment)) !== null) {
    if (match[1] !== undefined) parts.push(decodeXmlEntities(match[1]));
    else if (match[0].startsWith('<w:tab')) parts.push('\t');
    else parts.push('\n');
  }
  return parts.join('');
}

function parseStyleHeadingMap(stylesXml: string): Map<string, number> {
  const map = new Map<string, number>();
  const styleRe = /<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g;
  let m: RegExpExecArray | null;
  while ((m = styleRe.exec(stylesXml)) !== null) {
    const styleId = getAttr(m[1], 'w:styleId');
    if (!styleId) continue;
    const body = m[2];
    const outlineMatch = /<w:outlineLvl\b[^>]*w:val="(\d+)"/i.exec(body);
    if (outlineMatch) {
      const lvl = parseInt(outlineMatch[1], 10);
      if (lvl >= 0 && lvl <= 5) {
        map.set(styleId, lvl + 1);
        continue;
      }
    }
    const nameMatch = /<w:name\b[^>]*w:val="([^"]+)"/i.exec(body);
    const styleName = nameMatch ? decodeXmlEntities(nameMatch[1]) : '';
    const headingFromName = /^(?:heading|标题|title)\s*([1-6])?$/i.exec(styleName.trim());
    if (headingFromName) {
      if (headingFromName[1]) map.set(styleId, parseInt(headingFromName[1], 10));
      else if (/^title$/i.test(styleName.trim())) map.set(styleId, 1);
    }
  }
  return map;
}

function countWords(text: string): number {
  const trimmed = text.trim();
  if (!trimmed) return 0;
  const cjk = (trimmed.match(/[\u4E00-\u9FFF\u3400-\u4DBF\u3040-\u30FF\uAC00-\uD7AF]/g) ?? []).length;
  const nonCjk = trimmed
    .replace(/[\u4E00-\u9FFF\u3400-\u4DBF\u3040-\u30FF\uAC00-\uD7AF]/g, ' ')
    .trim();
  const latin = nonCjk ? nonCjk.split(/\s+/).filter(Boolean).length : 0;
  return cjk + latin;
}

export async function parseDocxArrayBuffer(
  buffer: ArrayBuffer,
  meta: {
    filePath: string;
    fileName: string;
    sizeBytes?: number;
    mtimeMs?: number;
    fingerprint?: string;
    source: 'local' | 'uploaded';
  }
): Promise<DocSummary> {
  const zip = await JSZip.loadAsync(buffer);
  const documentXml = await zip.file('word/document.xml')?.async('string');
  if (!documentXml) {
    throw new Error('无效的 .docx 文件（缺少 word/document.xml）');
  }

  const [stylesXml, commentsXml, coreXml, appXml] = await Promise.all([
    zip.file('word/styles.xml')?.async('string'),
    zip.file('word/comments.xml')?.async('string'),
    zip.file('docProps/core.xml')?.async('string'),
    zip.file('docProps/app.xml')?.async('string'),
  ]);

  const styleMap = stylesXml ? parseStyleHeadingMap(stylesXml) : new Map<string, number>();

  const properties: DocProperties = {};
  if (coreXml) {
    properties.title = extractTagText(coreXml, 'dc:title');
    properties.creator = extractTagText(coreXml, 'dc:creator');
    properties.lastModifiedBy = extractTagText(coreXml, 'cp:lastModifiedBy');
    properties.created = extractTagText(coreXml, 'dcterms:created');
    properties.modified = extractTagText(coreXml, 'dcterms:modified');
  }
  let pagesReported: number | undefined;
  if (appXml) {
    const p = extractTagText(appXml, 'Pages');
    if (p && /^\d+$/.test(p)) pagesReported = parseInt(p, 10);
  }

  const comments: DocComment[] = [];
  if (commentsXml) {
    const cRe = /<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g;
    let cm: RegExpExecArray | null;
    while ((cm = cRe.exec(commentsXml)) !== null) {
      const text = extractVisibleText(cm[2]).trim();
      if (text) {
        comments.push({
          id: getAttr(cm[1], 'w:id') ?? String(comments.length + 1),
          author: getAttr(cm[1], 'w:author') ?? 'Unknown',
          date: getAttr(cm[1], 'w:date'),
          text,
        });
      }
    }
  }

  const revisions: DocRevision[] = [];
  const rRe = /<w:(ins|del)\b([^>]*)>([\s\S]*?)<\/w:\1>/g;
  let rm: RegExpExecArray | null;
  while ((rm = rRe.exec(documentXml)) !== null) {
    const text = extractAnyText(rm[3]).trim();
    if (text) {
      revisions.push({
        id: getAttr(rm[2], 'w:id') ?? `rev-${revisions.length + 1}`,
        type: rm[1] === 'ins' ? 'insert' : 'delete',
        author: getAttr(rm[2], 'w:author') ?? 'Unknown',
        date: getAttr(rm[2], 'w:date'),
        text,
      });
    }
    if (revisions.length >= 200) break;
  }

  const outline: OutlineItem[] = [];
  const paragraphs: string[] = [];
  const pRe = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g;
  let pm: RegExpExecArray | null;
  let pIndex = 0;

  while ((pm = pRe.exec(documentXml)) !== null) {
    const body = pm[1];
    const text = extractVisibleText(body).replace(/\s+/g, ' ').trim();
    if (text) {
      paragraphs.push(text);
      const pPrMatch = /<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/.exec(body);
      let headingLevel: number | undefined;
      if (pPrMatch) {
        const pPr = pPrMatch[1];
        const direct = /<w:outlineLvl\b[^>]*w:val="(\d+)"/i.exec(pPr);
        if (direct) {
          const lvl = parseInt(direct[1], 10);
          if (lvl >= 0 && lvl <= 5) headingLevel = lvl + 1;
        }
        if (headingLevel === undefined) {
          const ps = /<w:pStyle\b[^>]*w:val="([^"]+)"/i.exec(pPr);
          if (ps) {
            const sid = decodeXmlEntities(ps[1]);
            headingLevel = styleMap.get(sid);
            if (headingLevel === undefined) {
              const fb = /^(?:Heading|标题)\s*([1-6])$/i.exec(sid);
              if (fb) headingLevel = parseInt(fb[1], 10);
            }
          }
        }
      }
      if (headingLevel !== undefined && text.length <= 240) {
        outline.push({
          id: `heading-${outline.length}`,
          level: headingLevel,
          text,
          paragraphIndex: pIndex,
        });
      }
    }
    pIndex++;
  }

  const fullText = paragraphs.join('\n');
  const sizeBytes = meta.sizeBytes ?? buffer.byteLength;
  const mtimeMs = meta.mtimeMs ?? Date.now();
  return {
    filePath: meta.filePath,
    fileName: meta.fileName,
    sizeBytes,
    mtimeMs,
    fingerprint: meta.fingerprint ?? `${meta.source}:${sizeBytes}:${mtimeMs}`,
    properties,
    stats: {
      paragraphs: paragraphs.length,
      words: countWords(fullText),
      characters: fullText.replace(/\s/g, '').length,
      tables: (documentXml.match(/<w:tbl\b/g) ?? []).length,
      images:
        (documentXml.match(/<w:drawing\b/g) ?? []).length +
        (documentXml.match(/<v:imagedata\b/g) ?? []).length,
      pagesReported,
    },
    outline,
    comments,
    revisions,
    previewText: fullText.slice(0, 1200),
    source: meta.source,
  };
}

export async function parseUploadedDocx(file: File, buffer: ArrayBuffer): Promise<DocSummary> {
  return parseDocxArrayBuffer(buffer, {
    filePath: `[已拖入] ${file.name}`,
    fileName: file.name,
    sizeBytes: file.size,
    mtimeMs: file.lastModified || Date.now(),
    fingerprint: `upload:${file.size}:${file.lastModified}`,
    source: 'uploaded',
  });
}
