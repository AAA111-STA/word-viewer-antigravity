import JSZip from 'jszip';
import type {
  DocComment,
  DocProperties,
  DocRevision,
  DocStats,
  OutlineItem,
} from './types.js';

export interface ParsedDocxMeta {
  properties: DocProperties;
  stats: DocStats;
  outline: OutlineItem[];
  comments: DocComment[];
  revisions: DocRevision[];
  previewText: string;
}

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

function extractVisibleTextFromXml(xmlFragment: string): string {
  // Remove deleted runs so visible text reflects current document text
  const withoutDeleted = xmlFragment.replace(/<w:del\b[^>]*>[\s\S]*?<\/w:del>/g, '');
  const parts: string[] = [];
  const tokenRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\s*\/>|<w:br(?:\s[^>]*)?\/>/g;
  let match: RegExpExecArray | null;
  while ((match = tokenRe.exec(withoutDeleted)) !== null) {
    if (match[1] !== undefined) {
      parts.push(decodeXmlEntities(match[1]));
    } else if (match[0].startsWith('<w:tab')) {
      parts.push('\t');
    } else {
      parts.push('\n');
    }
  }
  return parts.join('');
}

function extractAnyTextFromXml(xmlFragment: string): string {
  const parts: string[] = [];
  const tokenRe = /<w:(?:t|delText)(?:\s[^>]*)?>([\s\S]*?)<\/w:(?:t|delText)>|<w:tab\s*\/>|<w:br(?:\s[^>]*)?\/>/g;
  let match: RegExpExecArray | null;
  while ((match = tokenRe.exec(xmlFragment)) !== null) {
    if (match[1] !== undefined) {
      parts.push(decodeXmlEntities(match[1]));
    } else if (match[0].startsWith('<w:tab')) {
      parts.push('\t');
    } else {
      parts.push('\n');
    }
  }
  return parts.join('');
}

/**
 * Maps Word styleId -> heading level (1..6) using w:outlineLvl, style name, and styleId heuristics.
 * Handles localized Chinese/English Word templates (e.g. styleId="1" with w:name val="heading 1").
 */
function parseStyleHeadingMap(stylesXml: string): Map<string, number> {
  const map = new Map<string, number>();
  const styleRe = /<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g;
  let m: RegExpExecArray | null;

  while ((m = styleRe.exec(stylesXml)) !== null) {
    const attrs = m[1];
    const body = m[2];
    const styleId = getAttr(attrs, 'w:styleId');
    if (!styleId) continue;

    // 1. Explicit outlineLvl inside pPr (0-based: 0 => H1, 1 => H2, ..., 5 => H6)
    const outlineMatch = /<w:outlineLvl\b[^>]*w:val="(\d+)"/i.exec(body);
    if (outlineMatch) {
      const lvl = parseInt(outlineMatch[1], 10);
      if (lvl >= 0 && lvl <= 5) {
        map.set(styleId, lvl + 1);
        continue;
      }
    }

    // 2. Canonical style name
    const nameMatch = /<w:name\b[^>]*w:val="([^"]+)"/i.exec(body);
    const styleName = nameMatch ? decodeXmlEntities(nameMatch[1]) : '';
    const headingFromName = /^(?:heading|标题|title)\s*([1-6])?$/i.exec(styleName.trim());
    if (headingFromName) {
      if (headingFromName[1]) {
        map.set(styleId, parseInt(headingFromName[1], 10));
      } else if (/^title$/i.test(styleName.trim())) {
        map.set(styleId, 1);
      }
      continue;
    }

    // 3. Fallback on styleId pattern
    const headingFromId = /^(?:Heading|TOC|标题)([1-6])$/i.exec(styleId.trim());
    if (headingFromId) {
      map.set(styleId, parseInt(headingFromId[1], 10));
    }
  }

  return map;
}

function countWords(text: string): number {
  const trimmed = text.trim();
  if (!trimmed) return 0;
  // Count CJK characters individually + non-CJK whitespace-delimited words
  const cjkMatches = trimmed.match(/[\u4E00-\u9FFF\u3400-\u4DBF\u3040-\u30FF\uAC00-\uD7AF]/g);
  const cjkCount = cjkMatches ? cjkMatches.length : 0;
  const nonCjk = trimmed
    .replace(/[\u4E00-\u9FFF\u3400-\u4DBF\u3040-\u30FF\uAC00-\uD7AF]/g, ' ')
    .trim();
  const latinCount = nonCjk ? nonCjk.split(/\s+/).filter(Boolean).length : 0;
  return cjkCount + latinCount;
}

function parseCoreAndAppProps(coreXml?: string, appXml?: string): {
  properties: DocProperties;
  pagesReported?: number;
} {
  const properties: DocProperties = {};
  if (coreXml) {
    properties.title = extractTagText(coreXml, 'dc:title');
    properties.creator = extractTagText(coreXml, 'dc:creator');
    properties.subject = extractTagText(coreXml, 'dc:subject');
    properties.description = extractTagText(coreXml, 'dc:description');
    properties.lastModifiedBy = extractTagText(coreXml, 'cp:lastModifiedBy');
    properties.created = extractTagText(coreXml, 'dcterms:created');
    properties.modified = extractTagText(coreXml, 'dcterms:modified');
  }

  let pagesReported: number | undefined;
  if (appXml) {
    const pagesStr = extractTagText(appXml, 'Pages');
    if (pagesStr && /^\d+$/.test(pagesStr)) {
      pagesReported = parseInt(pagesStr, 10);
    }
  }

  return { properties, pagesReported };
}

function parseComments(commentsXml?: string): DocComment[] {
  if (!commentsXml) return [];
  const comments: DocComment[] = [];
  const re = /<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(commentsXml)) !== null) {
    const attrs = m[1];
    const body = m[2];
    const id = getAttr(attrs, 'w:id') ?? String(comments.length + 1);
    const author = getAttr(attrs, 'w:author') ?? 'Unknown';
    const date = getAttr(attrs, 'w:date');
    const text = extractVisibleTextFromXml(body).trim();
    if (text) {
      comments.push({ id, author, date, text });
    }
  }
  return comments;
}

function parseRevisions(documentXml: string): DocRevision[] {
  const revisions: DocRevision[] = [];
  const re = /<w:(ins|del)\b([^>]*)>([\s\S]*?)<\/w:\1>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(documentXml)) !== null) {
    const type = m[1] === 'ins' ? 'insert' : 'delete';
    const attrs = m[2];
    const body = m[3];
    const id = getAttr(attrs, 'w:id') ?? `${type}-${revisions.length + 1}`;
    const author = getAttr(attrs, 'w:author') ?? 'Unknown';
    const date = getAttr(attrs, 'w:date');
    const text = extractAnyTextFromXml(body).trim();
    if (text) {
      revisions.push({ id, type, author, date, text });
    }
    if (revisions.length >= 200) break;
  }
  return revisions;
}

export async function parseDocxBuffer(buffer: Buffer): Promise<ParsedDocxMeta> {
  const zip = await JSZip.loadAsync(buffer);

  const documentXml = await zip.file('word/document.xml')?.async('string');
  if (!documentXml) {
    throw new Error('Invalid .docx file: missing word/document.xml');
  }

  const [stylesXml, commentsXml, coreXml, appXml] = await Promise.all([
    zip.file('word/styles.xml')?.async('string'),
    zip.file('word/comments.xml')?.async('string'),
    zip.file('docProps/core.xml')?.async('string'),
    zip.file('docProps/app.xml')?.async('string'),
  ]);

  const styleHeadingMap = stylesXml ? parseStyleHeadingMap(stylesXml) : new Map<string, number>();
  const { properties, pagesReported } = parseCoreAndAppProps(coreXml, appXml);
  const comments = parseComments(commentsXml);
  const revisions = parseRevisions(documentXml);

  const outline: OutlineItem[] = [];
  const paragraphTexts: string[] = [];
  let nonEmptyParagraphs = 0;

  const pRe = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g;
  let pMatch: RegExpExecArray | null;
  let pIndex = 0;

  while ((pMatch = pRe.exec(documentXml)) !== null) {
    const pBody = pMatch[1];
    const text = extractVisibleTextFromXml(pBody).replace(/\s+/g, ' ').trim();

    if (text) {
      nonEmptyParagraphs++;
      paragraphTexts.push(text);

      // Detect heading level from pPr
      const pPrMatch = /<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/.exec(pBody);
      let headingLevel: number | undefined;

      if (pPrMatch) {
        const pPr = pPrMatch[1];
        const directOutline = /<w:outlineLvl\b[^>]*w:val="(\d+)"/i.exec(pPr);
        if (directOutline) {
          const lvl = parseInt(directOutline[1], 10);
          if (lvl >= 0 && lvl <= 5) {
            headingLevel = lvl + 1;
          }
        }
        if (headingLevel === undefined) {
          const pStyleMatch = /<w:pStyle\b[^>]*w:val="([^"]+)"/i.exec(pPr);
          if (pStyleMatch) {
            const styleId = decodeXmlEntities(pStyleMatch[1]);
            headingLevel = styleHeadingMap.get(styleId);
            if (headingLevel === undefined) {
              const fallback = /^(?:Heading|标题)\s*([1-6])$/i.exec(styleId);
              if (fallback) headingLevel = parseInt(fallback[1], 10);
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

  const fullText = paragraphTexts.join('\n');
  const tables = (documentXml.match(/<w:tbl\b/g) ?? []).length;
  const images =
    (documentXml.match(/<w:drawing\b/g) ?? []).length +
    (documentXml.match(/<v:imagedata\b/g) ?? []).length;

  const stats: DocStats = {
    paragraphs: nonEmptyParagraphs,
    words: countWords(fullText),
    characters: fullText.replace(/\s/g, '').length,
    tables,
    images,
    pagesReported,
  };

  const previewText = fullText.slice(0, 1200);

  return {
    properties,
    stats,
    outline,
    comments,
    revisions,
    previewText,
  };
}
