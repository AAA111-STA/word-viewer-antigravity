import { renderAsync } from 'docx-preview';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import { collectDocumentOMathElements, ommlElementToMathML } from './omml-mathml';

async function enhancePageModeMath(
  buffer: ArrayBuffer,
  bodyContainer: HTMLElement
): Promise<void> {
  try {
    const zip = await JSZip.loadAsync(buffer);
    const documentXml = await zip.file('word/document.xml')?.async('string');
    if (!documentXml || !documentXml.includes('oMath')) return;

    const { omathElements } = collectDocumentOMathElements(documentXml);
    if (omathElements.length === 0) return;

    // Collect rendered <math> nodes in the main body (excluding headers/footers)
    let domMaths = Array.from(
      bodyContainer.querySelectorAll<Element>('section.wv-docx > article math')
    );
    if (domMaths.length === 0) {
      domMaths = Array.from(bodyContainer.querySelectorAll<Element>('math'));
    }

    if (domMaths.length === omathElements.length) {
      for (let i = 0; i < domMaths.length; i++) {
        const { element: ommlEl, isBlock } = omathElements[i];
        const mathNode = ommlElementToMathML(ommlEl, document, isBlock);
        // Enable full-size display style for equations in centered/standalone paragraphs
        const hostParagraph = domMaths[i].closest('p');
        const isCentered =
          hostParagraph &&
          (hostParagraph.style.textAlign === 'center' ||
            window.getComputedStyle(hostParagraph).textAlign === 'center');
        if (isBlock || isCentered) {
          mathNode.setAttribute('displaystyle', 'true');
        }
        domMaths[i].replaceWith(mathNode);
      }
    }
  } catch {
    // Non-fatal: keep docx-preview's default MathML rendering
  }
}

function ooxmlBorderToCss(borderEl: Element | null): string | null {
  if (!borderEl) return null;
  const val =
    borderEl.getAttribute('w:val') ?? borderEl.getAttribute('val') ?? '';
  if (!val || val === 'none' || val === 'nil') return 'none';
  const szRaw = borderEl.getAttribute('w:sz') ?? borderEl.getAttribute('sz');
  const szEighths = szRaw ? parseInt(szRaw, 10) : 4;
  const px = Math.max(0.75, (Number.isFinite(szEighths) ? szEighths : 4) / 8 * 1.333);
  const colorRaw =
    borderEl.getAttribute('w:color') ?? borderEl.getAttribute('color') ?? 'auto';
  const color =
    !colorRaw || colorRaw === 'auto'
      ? '#000000'
      : /^[0-9a-fA-F]{6}$/.test(colorRaw)
        ? `#${colorRaw}`
        : colorRaw;
  const style =
    val === 'dashed' || val === 'dashSmallGap'
      ? 'dashed'
      : val === 'dotted'
        ? 'dotted'
        : val === 'double'
          ? 'double'
          : 'solid';
  return `${px.toFixed(2)}px ${style} ${color}`;
}

function directChild(el: Element, local: string): Element | null {
  for (const c of Array.from(el.children)) {
    if ((c.localName || c.nodeName.split(':').pop()) === local) return c;
  }
  return null;
}

function directChildren(el: Element, local: string): Element[] {
  return Array.from(el.children).filter(
    (c) => (c.localName || c.nodeName.split(':').pop()) === local
  );
}

/**
 * Fixes docx-preview's table border bug where `<w:tblBorders>` top/bottom are
 * applied to every `<td>` cell and `insideH`/`insideV` are ignored (breaking
 * standard academic three-line tables).
 */
async function enhancePageModeTables(
  buffer: ArrayBuffer,
  bodyContainer: HTMLElement
): Promise<void> {
  try {
    const zip = await JSZip.loadAsync(buffer);
    const documentXml = await zip.file('word/document.xml')?.async('string');
    if (!documentXml || !documentXml.includes('tblBorders')) return;

    const xmlDoc = new DOMParser().parseFromString(documentXml, 'application/xml');
    if (!xmlDoc.documentElement) return;

    const xmlTables: Element[] = [];
    function collectTables(node: Element) {
      const name = node.localName || node.nodeName.split(':').pop() || '';
      if (name === 'Fallback') return;
      if (name === 'tbl') {
        xmlTables.push(node);
      }
      for (const c of Array.from(node.children)) {
        collectTables(c);
      }
    }
    collectTables(xmlDoc.documentElement);

    let domTables = Array.from(
      bodyContainer.querySelectorAll<HTMLTableElement>('section.wv-docx > article table')
    );
    if (domTables.length === 0) {
      domTables = Array.from(bodyContainer.querySelectorAll<HTMLTableElement>('table'));
    }

    if (xmlTables.length === 0 || xmlTables.length !== domTables.length) return;

    for (let tIdx = 0; tIdx < xmlTables.length; tIdx++) {
      const xmlTbl = xmlTables[tIdx];
      const domTbl = domTables[tIdx];
      const tblPr = directChild(xmlTbl, 'tblPr');
      const tblBorders = tblPr ? directChild(tblPr, 'tblBorders') : null;
      if (!tblBorders) continue;

      const topCss = ooxmlBorderToCss(directChild(tblBorders, 'top'));
      const bottomCss = ooxmlBorderToCss(directChild(tblBorders, 'bottom'));
      const leftCss = ooxmlBorderToCss(
        directChild(tblBorders, 'left') ?? directChild(tblBorders, 'start')
      );
      const rightCss = ooxmlBorderToCss(
        directChild(tblBorders, 'right') ?? directChild(tblBorders, 'end')
      );
      const insideHCss = ooxmlBorderToCss(directChild(tblBorders, 'insideH'));
      const insideVCss = ooxmlBorderToCss(directChild(tblBorders, 'insideV'));

      const xmlRows = directChildren(xmlTbl, 'tr');
      const domRows = Array.from(domTbl.rows);
      if (xmlRows.length !== domRows.length || domRows.length === 0) continue;

      domTbl.style.borderCollapse = 'collapse';

      for (let r = 0; r < domRows.length; r++) {
        const xmlCells = directChildren(xmlRows[r], 'tc');
        const domCells = Array.from(domRows[r].cells);
        const isFirstRow = r === 0;
        const isLastRow = r === domRows.length - 1;

        for (let c = 0; c < domCells.length; c++) {
          const td = domCells[c];
          const isFirstCol = c === 0;
          const isLastCol = c === domCells.length - 1;

          // Apply table-level edge vs interior borders accurately
          if (isFirstRow) {
            if (topCss !== null) td.style.borderTop = topCss;
          } else if (insideHCss !== null) {
            td.style.borderTop = insideHCss;
          }

          if (isLastRow) {
            if (bottomCss !== null) td.style.borderBottom = bottomCss;
          } else if (insideHCss !== null) {
            td.style.borderBottom = insideHCss;
          }

          if (isFirstCol) {
            if (leftCss !== null) td.style.borderLeft = leftCss;
          } else if (insideVCss !== null) {
            td.style.borderLeft = insideVCss;
          }

          if (isLastCol) {
            if (rightCss !== null) td.style.borderRight = rightCss;
          } else if (insideVCss !== null) {
            td.style.borderRight = insideVCss;
          }

          // Apply explicit cell-level <w:tcBorders> overrides (e.g. header row underline)
          const xmlTc = xmlCells[c];
          const tcPr = xmlTc ? directChild(xmlTc, 'tcPr') : null;
          const tcBorders = tcPr ? directChild(tcPr, 'tcBorders') : null;
          if (tcBorders) {
            const cTop = ooxmlBorderToCss(directChild(tcBorders, 'top'));
            const cBot = ooxmlBorderToCss(directChild(tcBorders, 'bottom'));
            const cLeft = ooxmlBorderToCss(
              directChild(tcBorders, 'left') ?? directChild(tcBorders, 'start')
            );
            const cRight = ooxmlBorderToCss(
              directChild(tcBorders, 'right') ?? directChild(tcBorders, 'end')
            );
            if (cTop !== null) td.style.borderTop = cTop;
            if (cBot !== null) td.style.borderBottom = cBot;
            if (cLeft !== null) td.style.borderLeft = cLeft;
            if (cRight !== null) td.style.borderRight = cRight;
          }
        }
      }
    }
  } catch {
    // Non-fatal: keep docx-preview default table rendering
  }
}

export async function renderDocxPageMode(
  buffer: ArrayBuffer,
  bodyContainer: HTMLElement,
  styleContainer: HTMLElement
): Promise<void> {
  bodyContainer.innerHTML = '';
  styleContainer.innerHTML = '';

  const copyForEnhance = buffer.slice(0);
  await renderAsync(buffer, bodyContainer, styleContainer, {
    className: 'wv-docx',
    inWrapper: true,
    ignoreWidth: false,
    ignoreHeight: false,
    ignoreFonts: false,
    breakPages: true,
    ignoreLastRenderedPageBreak: false,
    experimental: true,
    trimXmlDeclaration: true,
    useBase64URL: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
    renderComments: false,
  });

  await Promise.all([
    enhancePageModeMath(copyForEnhance.slice(0), bodyContainer),
    enhancePageModeTables(copyForEnhance, bodyContainer),
  ]);
}

const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function prepareReflowBufferWithMathPlaceholders(
  buffer: ArrayBuffer
): Promise<{ arrayBuffer: ArrayBuffer; mathHtmlMap: Map<string, string> }> {
  const mathHtmlMap = new Map<string, string>();
  try {
    const zip = await JSZip.loadAsync(buffer);
    const documentXml = await zip.file('word/document.xml')?.async('string');
    if (!documentXml || !documentXml.includes('oMath')) {
      return { arrayBuffer: buffer, mathHtmlMap };
    }

    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(documentXml, 'application/xml');
    if (!xmlDoc.documentElement) {
      return { arrayBuffer: buffer, mathHtmlMap };
    }

    const targets: Array<{ node: Element; omml: Element; isBlock: boolean }> = [];
    const local = (el: Element) => el.localName || el.nodeName.split(':').pop() || '';

    function walk(el: Element) {
      const name = local(el);
      if (name === 'Fallback') return;
      if (name === 'oMathPara') {
        const innerMath = Array.from(el.children).find((c) => local(c) === 'oMath');
        if (innerMath) {
          targets.push({ node: el, omml: innerMath, isBlock: true });
        }
        return;
      }
      if (name === 'oMath') {
        targets.push({ node: el, omml: el, isBlock: false });
        return;
      }
      for (const child of Array.from(el.children)) {
        walk(child);
      }
    }

    walk(xmlDoc.documentElement);
    if (targets.length === 0) {
      return { arrayBuffer: buffer, mathHtmlMap };
    }

    targets.forEach(({ node, omml, isBlock }, idx) => {
      const token = `WVMATHTOKEN${idx}END`;
      const mathEl = ommlElementToMathML(omml, document, isBlock);
      if (isBlock) {
        mathEl.setAttribute('displaystyle', 'true');
      }
      const wrapper = document.createElement('div');
      wrapper.appendChild(mathEl);
      mathHtmlMap.set(
        token,
        isBlock
          ? `<div class="wv-math-block">${wrapper.innerHTML}</div>`
          : `<span class="wv-math-inline">${wrapper.innerHTML}</span>`
      );

      const run = xmlDoc.createElementNS(WORD_NS, 'w:r');
      const textEl = xmlDoc.createElementNS(WORD_NS, 'w:t');
      textEl.textContent = token;
      run.appendChild(textEl);
      node.parentNode?.replaceChild(run, node);
    });

    const serializer = new XMLSerializer();
    const patchedXml = serializer.serializeToString(xmlDoc);
    zip.file('word/document.xml', patchedXml);
    const patchedBuffer = await zip.generateAsync({ type: 'arraybuffer' });
    return { arrayBuffer: patchedBuffer, mathHtmlMap };
  } catch {
    return { arrayBuffer: buffer, mathHtmlMap };
  }
}

export async function renderDocxReflowMode(
  buffer: ArrayBuffer,
  container: HTMLElement
): Promise<void> {
  const { arrayBuffer, mathHtmlMap } = await prepareReflowBufferWithMathPlaceholders(
    buffer.slice(0)
  );
  const result = await mammoth.convertToHtml({ arrayBuffer });
  let html = result.value;
  if (mathHtmlMap.size > 0) {
    html = html.replace(/WVMATHTOKEN\d+END/g, (tok) => mathHtmlMap.get(tok) ?? tok);
  }
  container.innerHTML = `<article class="wv-reflow-article">${html}</article>`;
}

export function clearSearchHighlights(root: HTMLElement): void {
  const marks = root.querySelectorAll('mark.wv-search-hit');
  marks.forEach((mark) => {
    const parent = mark.parentNode;
    if (!parent) return;
    parent.replaceChild(document.createTextNode(mark.textContent ?? ''), mark);
    parent.normalize();
  });
}

export function applySearchHighlights(root: HTMLElement, query: string): HTMLElement[] {
  clearSearchHighlights(root);
  const trimmed = query.trim();
  if (!trimmed) return [];

  const lowerQuery = trimmed.toLowerCase();
  const hits: HTMLElement[] = [];

  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
    acceptNode(node) {
      if (!node.nodeValue || !node.nodeValue.trim()) return NodeFilter.FILTER_REJECT;
      const parentTag = node.parentElement?.tagName;
      if (parentTag === 'STYLE' || parentTag === 'SCRIPT') return NodeFilter.FILTER_REJECT;
      if (node.parentElement?.closest('math')) return NodeFilter.FILTER_REJECT;
      return NodeFilter.FILTER_ACCEPT;
    },
  });

  const textNodes: Text[] = [];
  let current: Node | null;
  while ((current = walker.nextNode())) {
    textNodes.push(current as Text);
  }

  for (const textNode of textNodes) {
    const text = textNode.nodeValue ?? '';
    const lowerText = text.toLowerCase();
    let startIdx = 0;
    let foundIdx = lowerText.indexOf(lowerQuery, startIdx);
    if (foundIdx === -1) continue;

    const frag = document.createDocumentFragment();
    while (foundIdx !== -1) {
      if (foundIdx > startIdx) {
        frag.appendChild(document.createTextNode(text.slice(startIdx, foundIdx)));
      }
      const mark = document.createElement('mark');
      mark.className = 'wv-search-hit';
      mark.textContent = text.slice(foundIdx, foundIdx + trimmed.length);
      frag.appendChild(mark);
      hits.push(mark);

      startIdx = foundIdx + trimmed.length;
      foundIdx = lowerText.indexOf(lowerQuery, startIdx);
      if (hits.length >= 1500) break;
    }
    if (startIdx < text.length) {
      frag.appendChild(document.createTextNode(text.slice(startIdx)));
    }
    textNode.parentNode?.replaceChild(frag, textNode);
    if (hits.length >= 1500) break;
  }

  return hits;
}

export function setActiveSearchHit(hits: HTMLElement[], activeIndex: number): void {
  hits.forEach((el, idx) => {
    el.classList.toggle('wv-search-hit-active', idx === activeIndex);
  });
  const active = hits[activeIndex];
  if (active) {
    active.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }
}

function normalizeMatchText(text: string): string {
  return text.replace(/\s+/g, ' ').trim().toLowerCase();
}

export function scrollToHeadingInDom(root: HTMLElement, headingText: string): boolean {
  const target = normalizeMatchText(headingText);
  if (!target) return false;

  const candidates = Array.from(
    root.querySelectorAll<HTMLElement>('h1, h2, h3, h4, h5, h6, p, div, span')
  );

  // First pass: exact normalized match on block-like elements
  let matched: HTMLElement | null = null;
  for (const el of candidates) {
    if (el.tagName === 'SPAN' && el.parentElement && el.parentElement.tagName === 'P') continue;
    const txt = normalizeMatchText(el.textContent ?? '');
    if (!txt || txt.length > target.length + 120) continue;
    if (txt === target) {
      matched = el;
      break;
    }
  }

  // Second pass: substring match
  if (!matched) {
    for (const el of candidates) {
      if (el.tagName === 'DIV' && el.children.length > 3) continue;
      const txt = normalizeMatchText(el.textContent ?? '');
      if (txt.includes(target) && txt.length <= Math.max(target.length * 3, 260)) {
        matched = el;
        break;
      }
    }
  }

  if (!matched) return false;

  matched.scrollIntoView({ behavior: 'smooth', block: 'start' });
  matched.classList.remove('wv-heading-flash');
  void matched.offsetWidth;
  matched.classList.add('wv-heading-flash');
  window.setTimeout(() => matched?.classList.remove('wv-heading-flash'), 1800);
  return true;
}
