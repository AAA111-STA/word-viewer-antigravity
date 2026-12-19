const MATHML_NS = 'http://www.w3.org/1998/Math/MathML';

const ACCENT_MAP: Record<string, string> = {
  '\u0302': '^', // circumflex / hat
  '\u0304': '\u00AF', // macron / bar
  '\u0305': '\u00AF', // overline
  '\u0303': '~', // tilde
  '\u20D7': '\u2192', // right arrow / vec
  '\u20D6': '\u2190', // left arrow
  '\u0307': '\u02D9', // dot
  '\u0308': '\u00A8', // ddot
  '\u030C': '\u02C7', // check / caron
  '\u0306': '\u02D8', // breve
  '\u0301': '\u00B4', // acute
  '\u0300': '`', // grave
};

function localName(el: Element): string {
  return el.localName || el.nodeName.split(':').pop() || '';
}

function childElements(el: Element): Element[] {
  return Array.from(el.children);
}

function findChild(el: Element, name: string): Element | null {
  for (const child of Array.from(el.children)) {
    if (localName(child) === name) return child;
  }
  return null;
}

function getOmmlVal(parent: Element | null, childName: string): string | null {
  if (!parent) return null;
  const child = findChild(parent, childName);
  if (!child) return null;
  return (
    child.getAttribute('m:val') ??
    child.getAttribute('w:val') ??
    child.getAttribute('val') ??
    null
  );
}

function createMml(doc: Document, tag: string, attrs?: Record<string, string>): Element {
  const el = doc.createElementNS(MATHML_NS, tag);
  if (attrs) {
    for (const [k, v] of Object.entries(attrs)) {
      el.setAttribute(k, v);
    }
  }
  return el;
}

function createMrow(doc: Document, nodes: Element[]): Element {
  if (nodes.length === 1) return nodes[0];
  const row = createMml(doc, 'mrow');
  for (const n of nodes) row.appendChild(n);
  return row;
}

function extractText(el: Element): string {
  let out = '';
  for (const node of Array.from(el.childNodes)) {
    if (node.nodeType === Node.TEXT_NODE) {
      out += node.nodeValue ?? '';
    } else if (node.nodeType === Node.ELEMENT_NODE) {
      const child = node as Element;
      const name = localName(child);
      if (name === 't' || name === 'r') {
        out += extractText(child);
      }
    }
  }
  return out;
}

const OPERATOR_RE = /^[=+\-*/<>≤≥≠≈≡∼∝±∓×÷·⋅∘⊗⊕∑∏∫∮⋂⋃∧∨¬⇒⇔→←↔∈∉⊂⊃⊆⊇∅∞∂∇()\[\]{}|,;:!′″]+$/;
const NUMBER_RE = /^\d+(?:\.\d+)?$/;

function tokenizeMathRun(
  doc: Document,
  text: string,
  options: { isNormal: boolean; sty?: string | null; isFunctionName?: boolean }
): Element[] {
  if (!text) return [];

  if (options.isFunctionName) {
    const mi = createMml(doc, 'mi', { mathvariant: 'normal' });
    mi.textContent = text;
    return [mi];
  }

  let variant: string | undefined;
  if (options.isNormal || options.sty === 'p') {
    variant = 'normal';
  } else if (options.sty === 'b') {
    variant = 'bold';
  } else if (options.sty === 'bi') {
    variant = 'bold-italic';
  }

  // Split into meaningful math tokens while keeping whitespace spacing natural
  const tokens = text.match(
    /\d+(?:\.\d+)?|[A-Za-z]+|[\u0370-\u03FF\u2100-\u214F]|[\u4E00-\u9FFF\u3000-\u303F\uFF00-\uFFEF]+|[=+\-*/<>≤≥≠≈≡∼∝±∓×÷·⋅∘⊗⊕∑∏∫∮⋂⋃∧∨¬⇒⇔→←↔∈∉⊂⊃⊆⊇∅∞∂∇()\[\]{}|,;:!′″]|\s+|./g
  );
  if (!tokens) return [];

  const result: Element[] = [];
  for (const tok of tokens) {
    if (/^\s+$/.test(tok)) {
      // Preserve intentional multi-space separation inside linear equations
      if (tok.length >= 2) {
        const mspace = createMml(doc, 'mspace', { width: `${Math.min(tok.length * 0.3, 2.5)}em` });
        result.push(mspace);
      }
      continue;
    }

    if (NUMBER_RE.test(tok)) {
      const mn = createMml(doc, 'mn', variant && variant !== 'normal' ? { mathvariant: variant } : undefined);
      mn.textContent = tok;
      result.push(mn);
    } else if (OPERATOR_RE.test(tok)) {
      const mo = createMml(doc, 'mo');
      mo.textContent = tok === '-' ? '\u2212' : tok;
      result.push(mo);
    } else if (/^[\u4E00-\u9FFF\u3000-\u303F\uFF00-\uFFEF]+$/.test(tok)) {
      const mtext = createMml(doc, 'mtext');
      mtext.textContent = tok;
      result.push(mtext);
    } else {
      const attrs: Record<string, string> = {};
      if (variant) {
        attrs.mathvariant = variant;
      } else if (tok.length > 1 && /^[A-Za-z]+$/.test(tok)) {
        // Multi-character identifiers (min, max, sin, DSM, DEM) look best upright unless explicitly italic
        const knownFuncs = new Set([
          'sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan',
          'sinh', 'cosh', 'tanh', 'log', 'ln', 'exp', 'min', 'max', 'lim', 'sup', 'inf',
          'det', 'dim', 'arg', 'deg', 'gcd', 'mod', 'Pr', 'Var', 'Cov', 'RMSE', 'MAE',
          'NDVI', 'SVF', 'DSM', 'DEM', 'STD', 'Mean',
        ]);
        if (knownFuncs.has(tok)) {
          attrs.mathvariant = 'normal';
        }
      }
      const mi = createMml(doc, 'mi', Object.keys(attrs).length ? attrs : undefined);
      mi.textContent = tok;
      result.push(mi);
    }
  }
  return result;
}

function convertChildren(doc: Document, parent: Element | null, isFunctionName = false): Element[] {
  if (!parent) return [];
  const out: Element[] = [];
  for (const child of childElements(parent)) {
    const name = localName(child);
    if (name.endsWith('Pr') || name === 'ctrlPr') continue;
    out.push(...convertNode(doc, child, isFunctionName));
  }
  return out;
}

function convertNode(doc: Document, el: Element, isFunctionName = false): Element[] {
  const name = localName(el);

  switch (name) {
    case 'r': {
      const rPr = findChild(el, 'rPr');
      const isNormal = Boolean(rPr && findChild(rPr, 'nor'));
      const sty = getOmmlVal(rPr, 'sty');
      const text = extractText(el);
      return tokenizeMathRun(doc, text, { isNormal, sty, isFunctionName });
    }

    case 'f': {
      const fPr = findChild(el, 'fPr');
      const type = getOmmlVal(fPr, 'type');
      const numNodes = convertChildren(doc, findChild(el, 'num'));
      const denNodes = convertChildren(doc, findChild(el, 'den'));
      if (type === 'lin') {
        const row = createMml(doc, 'mrow');
        row.appendChild(createMrow(doc, numNodes));
        const slash = createMml(doc, 'mo');
        slash.textContent = '/';
        row.appendChild(slash);
        row.appendChild(createMrow(doc, denNodes));
        return [row];
      }
      const mfrac = createMml(doc, 'mfrac', type === 'noBar' ? { linethickness: '0' } : undefined);
      mfrac.appendChild(createMrow(doc, numNodes));
      mfrac.appendChild(createMrow(doc, denNodes));
      return [mfrac];
    }

    case 'sSup': {
      const base = createMrow(doc, convertChildren(doc, findChild(el, 'e')));
      const sup = createMrow(doc, convertChildren(doc, findChild(el, 'sup')));
      const msup = createMml(doc, 'msup');
      msup.appendChild(base);
      msup.appendChild(sup);
      return [msup];
    }

    case 'sSub': {
      const base = createMrow(doc, convertChildren(doc, findChild(el, 'e')));
      const sub = createMrow(doc, convertChildren(doc, findChild(el, 'sub')));
      const msub = createMml(doc, 'msub');
      msub.appendChild(base);
      msub.appendChild(sub);
      return [msub];
    }

    case 'sSubSup': {
      const base = createMrow(doc, convertChildren(doc, findChild(el, 'e')));
      const sub = createMrow(doc, convertChildren(doc, findChild(el, 'sub')));
      const sup = createMrow(doc, convertChildren(doc, findChild(el, 'sup')));
      const msubsup = createMml(doc, 'msubsup');
      msubsup.appendChild(base);
      msubsup.appendChild(sub);
      msubsup.appendChild(sup);
      return [msubsup];
    }

    case 'sPre': {
      const base = createMrow(doc, convertChildren(doc, findChild(el, 'e')));
      const sub = createMrow(doc, convertChildren(doc, findChild(el, 'sub')));
      const sup = createMrow(doc, convertChildren(doc, findChild(el, 'sup')));
      const mmulti = createMml(doc, 'mmultiscripts');
      mmulti.appendChild(base);
      mmulti.appendChild(createMml(doc, 'mprescripts'));
      mmulti.appendChild(sub);
      mmulti.appendChild(sup);
      return [mmulti];
    }

    case 'rad': {
      const radPr = findChild(el, 'radPr');
      const degHide = getOmmlVal(radPr, 'degHide') === '1';
      const degNodes = convertChildren(doc, findChild(el, 'deg'));
      const baseNodes = convertChildren(doc, findChild(el, 'e'));
      if (degHide || degNodes.length === 0) {
        const msqrt = createMml(doc, 'msqrt');
        for (const n of baseNodes) msqrt.appendChild(n);
        return [msqrt];
      }
      const mroot = createMml(doc, 'mroot');
      mroot.appendChild(createMrow(doc, baseNodes));
      mroot.appendChild(createMrow(doc, degNodes));
      return [mroot];
    }

    case 'nary': {
      const naryPr = findChild(el, 'naryPr');
      // Per ISO/IEC 29500-1 §22.1.2.70, omitted chr defaults to integral ∫
      const chr = getOmmlVal(naryPr, 'chr') ?? '\u222B';
      const limLoc = getOmmlVal(naryPr, 'limLoc') ?? (chr === '\u222B' ? 'subSup' : 'undOvr');
      const subHide = getOmmlVal(naryPr, 'subHide') === '1';
      const supHide = getOmmlVal(naryPr, 'supHide') === '1';

      const subNodes = subHide ? [] : convertChildren(doc, findChild(el, 'sub'));
      const supNodes = supHide ? [] : convertChildren(doc, findChild(el, 'sup'));
      const bodyNodes = convertChildren(doc, findChild(el, 'e'));

      const op = createMml(doc, 'mo', { largeop: 'true', movablelimits: 'true' });
      op.textContent = chr;

      let opWithLimits: Element = op;
      const useUndOvr = limLoc === 'undOvr';
      if (subNodes.length > 0 && supNodes.length > 0) {
        opWithLimits = createMml(doc, useUndOvr ? 'munderover' : 'msubsup');
        opWithLimits.appendChild(op);
        opWithLimits.appendChild(createMrow(doc, subNodes));
        opWithLimits.appendChild(createMrow(doc, supNodes));
      } else if (subNodes.length > 0) {
        opWithLimits = createMml(doc, useUndOvr ? 'munder' : 'msub');
        opWithLimits.appendChild(op);
        opWithLimits.appendChild(createMrow(doc, subNodes));
      } else if (supNodes.length > 0) {
        opWithLimits = createMml(doc, useUndOvr ? 'mover' : 'msup');
        opWithLimits.appendChild(op);
        opWithLimits.appendChild(createMrow(doc, supNodes));
      }

      const row = createMml(doc, 'mrow');
      row.appendChild(opWithLimits);
      if (bodyNodes.length > 0) {
        row.appendChild(createMrow(doc, bodyNodes));
      }
      return [row];
    }

    case 'd': {
      const dPr = findChild(el, 'dPr');
      const begChr = getOmmlVal(dPr, 'begChr') ?? '(';
      const endChr = getOmmlVal(dPr, 'endChr') ?? ')';
      const sepChr = getOmmlVal(dPr, 'sepChr') ?? '|';
      const row = createMml(doc, 'mrow');

      if (begChr) {
        const openMo = createMml(doc, 'mo', { fence: 'true', stretchy: 'true' });
        openMo.textContent = begChr;
        row.appendChild(openMo);
      }

      const eChildren = childElements(el).filter((c) => localName(c) === 'e');
      eChildren.forEach((eEl, idx) => {
        if (idx > 0 && sepChr) {
          const sepMo = createMml(doc, 'mo', { separator: 'true', stretchy: 'true' });
          sepMo.textContent = sepChr;
          row.appendChild(sepMo);
        }
        const inner = convertChildren(doc, eEl);
        if (inner.length > 0) row.appendChild(createMrow(doc, inner));
      });

      if (endChr) {
        const closeMo = createMml(doc, 'mo', { fence: 'true', stretchy: 'true' });
        closeMo.textContent = endChr;
        row.appendChild(closeMo);
      }
      return [row];
    }

    case 'acc': {
      const accPr = findChild(el, 'accPr');
      const rawChr = getOmmlVal(accPr, 'chr') ?? '\u0302';
      const mapped = ACCENT_MAP[rawChr] ?? rawChr;
      const base = createMrow(doc, convertChildren(doc, findChild(el, 'e')));
      const mover = createMml(doc, 'mover', { accent: 'true' });
      const mo = createMml(doc, 'mo');
      mo.textContent = mapped;
      mover.appendChild(base);
      mover.appendChild(mo);
      return [mover];
    }

    case 'bar': {
      const barPr = findChild(el, 'barPr');
      const pos = getOmmlVal(barPr, 'pos') ?? 'top';
      const base = createMrow(doc, convertChildren(doc, findChild(el, 'e')));
      if (pos === 'bot') {
        const munder = createMml(doc, 'munder', { accentunder: 'true' });
        const mo = createMml(doc, 'mo', { stretchy: 'true' });
        mo.textContent = '_';
        munder.appendChild(base);
        munder.appendChild(mo);
        return [munder];
      }
      const mover = createMml(doc, 'mover', { accent: 'true' });
      const mo = createMml(doc, 'mo', { stretchy: 'true' });
      mo.textContent = '\u00AF';
      mover.appendChild(base);
      mover.appendChild(mo);
      return [mover];
    }

    case 'limLow': {
      const base = createMrow(doc, convertChildren(doc, findChild(el, 'e')));
      const lim = createMrow(doc, convertChildren(doc, findChild(el, 'lim')));
      const munder = createMml(doc, 'munder');
      munder.appendChild(base);
      munder.appendChild(lim);
      return [munder];
    }

    case 'limUpp': {
      const base = createMrow(doc, convertChildren(doc, findChild(el, 'e')));
      const lim = createMrow(doc, convertChildren(doc, findChild(el, 'lim')));
      const mover = createMml(doc, 'mover');
      mover.appendChild(base);
      mover.appendChild(lim);
      return [mover];
    }

    case 'func': {
      const fName = createMrow(doc, convertChildren(doc, findChild(el, 'fName'), true));
      const arg = createMrow(doc, convertChildren(doc, findChild(el, 'e')));
      const row = createMml(doc, 'mrow');
      row.appendChild(fName);
      const applyOp = createMml(doc, 'mo');
      applyOp.textContent = '\u2061'; // invisible function application
      row.appendChild(applyOp);
      row.appendChild(arg);
      return [row];
    }

    case 'groupChr': {
      const gp = findChild(el, 'groupChrPr');
      const chr = getOmmlVal(gp, 'chr') ?? '\u23DF';
      const pos = getOmmlVal(gp, 'pos') ?? 'bot';
      const base = createMrow(doc, convertChildren(doc, findChild(el, 'e')));
      const wrap = createMml(doc, pos === 'top' ? 'mover' : 'munder');
      const mo = createMml(doc, 'mo', { stretchy: 'true' });
      mo.textContent = chr;
      wrap.appendChild(base);
      wrap.appendChild(mo);
      return [wrap];
    }

    case 'm': {
      const mtable = createMml(doc, 'mtable');
      for (const mr of childElements(el)) {
        if (localName(mr) !== 'mr') continue;
        const mtr = createMml(doc, 'mtr');
        for (const cell of childElements(mr)) {
          if (localName(cell) !== 'e') continue;
          const mtd = createMml(doc, 'mtd');
          const inner = convertChildren(doc, cell);
          for (const n of inner) mtd.appendChild(n);
          mtr.appendChild(mtd);
        }
        mtable.appendChild(mtr);
      }
      return [mtable];
    }

    case 'eqArr': {
      const mtable = createMml(doc, 'mtable', { columnalign: 'left' });
      for (const eEl of childElements(el)) {
        if (localName(eEl) !== 'e') continue;
        const mtr = createMml(doc, 'mtr');
        const mtd = createMml(doc, 'mtd');
        const inner = convertChildren(doc, eEl);
        for (const n of inner) mtd.appendChild(n);
        mtr.appendChild(mtd);
        mtable.appendChild(mtr);
      }
      return [mtable];
    }

    case 'borderBox': {
      const row = createMml(doc, 'mrow', { class: 'wv-math-borderbox' });
      for (const n of convertChildren(doc, findChild(el, 'e'))) row.appendChild(n);
      return [row];
    }

    case 'box':
    case 'e':
    case 'num':
    case 'den':
    case 'sub':
    case 'sup':
    case 'deg':
    case 'lim':
    case 'fName':
    case 'oMath':
    case 'oMathPara':
      return convertChildren(doc, el, isFunctionName);

    default:
      return convertChildren(doc, el, isFunctionName);
  }
}

export function ommlElementToMathML(
  ommlEl: Element,
  targetDoc: Document,
  displayBlock = false
): Element {
  const math = createMml(targetDoc, 'math', {
    xmlns: MATHML_NS,
    display: displayBlock ? 'block' : 'inline',
  });
  const children = convertChildren(targetDoc, ommlEl);
  for (const child of children) {
    math.appendChild(child);
  }
  return math;
}

/**
 * Collects all `<m:oMath>` elements from `word/document.xml` in document order,
 * skipping `<mc:Fallback>` branches so indices match rendered body order.
 */
export function collectDocumentOMathElements(documentXml: string): {
  omathElements: Array<{ element: Element; isBlock: boolean }>;
} {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(documentXml, 'application/xml');
  const out: Array<{ element: Element; isBlock: boolean }> = [];

  function walk(node: Element) {
    const name = localName(node);
    if (name === 'Fallback') return;
    if (name === 'oMath') {
      const parentName = node.parentElement ? localName(node.parentElement) : '';
      out.push({
        element: node,
        isBlock: parentName === 'oMathPara',
      });
      return;
    }
    for (const child of childElements(node)) {
      walk(child);
    }
  }

  if (xmlDoc.documentElement) {
    walk(xmlDoc.documentElement);
  }
  return { omathElements: out };
}
