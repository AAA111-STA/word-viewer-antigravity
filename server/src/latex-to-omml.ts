/**
 * Lightweight, zero-dependency LaTeX math -> Office Math Markup Language (OMML) converter.
 * Produces valid `<m:oMath>` / `<m:oMathPara>` XML natively editable in Microsoft Word,
 * WPS Office, and rendered cleanly by Word Viewer.
 */

const GREEK_AND_SYMBOLS: Record<string, string> = {
  // Lowercase Greek
  alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', epsilon: 'ϵ', varepsilon: 'ε',
  zeta: 'ζ', eta: 'η', theta: 'θ', vartheta: 'ϑ', iota: 'ι', kappa: 'κ',
  lambda: 'λ', mu: 'μ', nu: 'ν', xi: 'ξ', pi: 'π', varpi: 'ϖ',
  rho: 'ρ', varrho: 'ϱ', sigma: 'σ', varsigma: 'ς', tau: 'τ', upsilon: 'υ',
  phi: 'ϕ', varphi: 'φ', chi: 'χ', psi: 'ψ', omega: 'ω',
  // Uppercase Greek
  Gamma: 'Γ', Delta: 'Δ', Theta: 'Θ', Lambda: 'Λ', Xi: 'Ξ', Pi: 'Π',
  Sigma: 'Σ', Upsilon: 'Υ', Phi: 'Φ', Psi: 'Ψ', Omega: 'Ω',
  // Binary / Relation operators
  pm: '±', mp: '∓', times: '×', div: '÷', cdot: '·', ast: '∗', star: '⋆',
  circ: '∘', bullet: '•', oplus: '⊕', otimes: '⊗', cap: '∩', cup: '∪',
  le: '≤', leq: '≤', ge: '≥', geq: '≥', ne: '≠', neq: '≠', approx: '≈',
  equiv: '≡', sim: '∼', simeq: '≃', cong: '≅', propto: '∝', ll: '≪', gg: '≫',
  in: '∈', notin: '∉', subset: '⊂', supset: '⊃', subseteq: '⊆', supseteq: '⊇',
  forall: '∀', exists: '∃', neg: '¬', land: '∧', lor: '∨',
  to: '→', rightarrow: '→', leftarrow: '←', leftrightarrow: '↔',
  Rightarrow: '⇒', Leftarrow: '⇐', Leftrightarrow: '⇔', iff: '⇔', mapsto: '↦',
  // Misc math
  infty: '∞', partial: '∂', nabla: '∇', emptyset: '∅', varnothing: '∅',
  angle: '∠', perp: '⊥', parallel: '∥', therefore: '∴', because: '∵',
  dots: '…', ldots: '…', cdots: '⋯', vdots: '⋮', ddots: '⋱',
  prime: '′', deg: '°', '%': '%', '{': '{', '}': '}', ',': ' ', ';': ' ',
  quad: '  ', qquad: '    ', ' ': ' ',
};

const NARY_OPS: Record<string, { chr: string; limLoc: 'undOvr' | 'subSup' }> = {
  sum: { chr: '∑', limLoc: 'undOvr' },
  prod: { chr: '∏', limLoc: 'undOvr' },
  coprod: { chr: '∐', limLoc: 'undOvr' },
  int: { chr: '∫', limLoc: 'subSup' },
  iint: { chr: '∬', limLoc: 'subSup' },
  iiint: { chr: '∭', limLoc: 'subSup' },
  oint: { chr: '∮', limLoc: 'subSup' },
  bigcup: { chr: '⋃', limLoc: 'undOvr' },
  bigcap: { chr: '⋂', limLoc: 'undOvr' },
};

const ACCENT_CMDS: Record<string, string> = {
  hat: '\u0302',
  widehat: '\u0302',
  bar: '\u0304',
  overline: '\u0305',
  tilde: '\u0303',
  widetilde: '\u0303',
  vec: '\u20D7',
  dot: '\u0307',
  ddot: '\u0308',
  check: '\u030C',
  breve: '\u0306',
};

const UPRIGHT_FUNCS = new Set([
  'sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan',
  'sinh', 'cosh', 'tanh', 'log', 'ln', 'exp', 'min', 'max', 'lim', 'sup', 'inf',
  'det', 'dim', 'arg', 'gcd', 'Pr', 'mod',
]);

function escXml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function mRun(text: string, normal = false): string {
  if (!text) return '';
  const rPr = normal ? '<m:rPr><m:nor/></m:rPr>' : '';
  return `<m:r>${rPr}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Cambria Math"/></w:rPr><m:t xml:space="preserve">${escXml(text)}</m:t></m:r>`;
}

class LatexParser {
  private pos = 0;
  private readonly src: string;

  constructor(src: string) {
    this.src = src.trim();
  }

  private eof(): boolean {
    return this.pos >= this.src.length;
  }

  private peek(): string {
    return this.src[this.pos] ?? '';
  }

  private skipSpaces(): void {
    while (!this.eof() && /\s/.test(this.peek())) this.pos++;
  }

  private readCommand(): string {
    // Assumes current char is '\'
    this.pos++;
    if (this.eof()) return '';
    const ch = this.peek();
    if (!/[A-Za-z]/.test(ch)) {
      this.pos++;
      return ch;
    }
    const start = this.pos;
    while (!this.eof() && /[A-Za-z]/.test(this.peek())) this.pos++;
    return this.src.slice(start, this.pos);
  }

  private readBalanced(open: string, close: string): string {
    this.skipSpaces();
    if (this.peek() !== open) return '';
    this.pos++;
    let depth = 1;
    const start = this.pos;
    while (!this.eof() && depth > 0) {
      const ch = this.peek();
      if (ch === '\\') {
        this.pos += 2;
        continue;
      }
      if (ch === open) depth++;
      else if (ch === close) depth--;
      this.pos++;
    }
    return this.src.slice(start, Math.max(start, this.pos - 1));
  }

  private readGroupOrAtomRaw(): string {
    this.skipSpaces();
    if (this.eof()) return '';
    if (this.peek() === '{') {
      return this.readBalanced('{', '}');
    }
    if (this.peek() === '\\') {
      const start = this.pos;
      const cmd = this.readCommand();
      // Attach mandatory arguments for common commands when used bare as sup/sub atom
      if (cmd === 'frac' || cmd === 'dfrac' || cmd === 'tfrac') {
        const a = this.readGroupOrAtomRaw();
        const b = this.readGroupOrAtomRaw();
        return `\\${cmd}{${a}}{${b}}`;
      }
      if (ACCENT_CMDS[cmd] || cmd === 'sqrt' || cmd === 'mathrm' || cmd === 'text' || cmd === 'mathbf') {
        const a = this.readGroupOrAtomRaw();
        return `\\${cmd}{${a}}`;
      }
      return this.src.slice(start, this.pos);
    }
    const ch = this.peek();
    this.pos++;
    return ch;
  }

  private parseSubExpr(raw: string): string {
    return new LatexParser(raw).parseSequence();
  }

  private parseMatrixEnv(envName: string): string {
    const endMarker = `\\end{${envName}}`;
    const endIdx = this.src.indexOf(endMarker, this.pos);
    const body = endIdx >= 0 ? this.src.slice(this.pos, endIdx) : this.src.slice(this.pos);
    this.pos = endIdx >= 0 ? endIdx + endMarker.length : this.src.length;

    const rows = body
      .split(/\\\\/)
      .map((r) => r.trim())
      .filter(Boolean);

    const rowsXml = rows
      .map((row) => {
        const cells = row.split('&').map((cell) => `<m:e>${this.parseSubExpr(cell)}</m:e>`);
        return `<m:mr>${cells.join('')}</m:mr>`;
      })
      .join('');

    const matrixXml = `<m:m>${rowsXml}</m:m>`;
    const delimMap: Record<string, [string, string]> = {
      pmatrix: ['(', ')'],
      bmatrix: ['[', ']'],
      Bmatrix: ['{', '}'],
      vmatrix: ['|', '|'],
      Vmatrix: ['‖', '‖'],
      cases: ['{', ''],
    };
    const delim = delimMap[envName];
    if (delim) {
      return `<m:d><m:dPr><m:begChr m:val="${escXml(delim[0])}"/><m:endChr m:val="${escXml(delim[1])}"/></m:dPr><m:e>${matrixXml}</m:e></m:d>`;
    }
    return matrixXml;
  }

  private parseLeftRightDelimiter(): string {
    this.skipSpaces();
    const readDelimChar = (): string => {
      this.skipSpaces();
      if (this.peek() === '\\') {
        const c = this.readCommand();
        if (c === '{' || c === '}' || c === '|') return c;
        if (c === 'langle') return '⟨';
        if (c === 'rangle') return '⟩';
        if (c === 'lfloor') return '⌊';
        if (c === 'rfloor') return '⌋';
        if (c === 'lceil') return '⌈';
        if (c === 'rceil') return '⌉';
        return GREEK_AND_SYMBOLS[c] ?? '';
      }
      const ch = this.peek();
      this.pos++;
      return ch === '.' ? '' : ch;
    };

    const beg = readDelimChar();
    // Scan until matching \right
    let depth = 1;
    const start = this.pos;
    let endPos = this.src.length;
    while (!this.eof() && depth > 0) {
      if (this.src.startsWith('\\left', this.pos)) {
        depth++;
        this.pos += 5;
        continue;
      }
      if (this.src.startsWith('\\right', this.pos)) {
        depth--;
        if (depth === 0) {
          endPos = this.pos;
          this.pos += 6;
          break;
        }
        this.pos += 6;
        continue;
      }
      this.pos++;
    }
    const inner = this.src.slice(start, endPos);
    const end = depth === 0 ? readDelimChar() : '';
    return `<m:d><m:dPr><m:begChr m:val="${escXml(beg)}"/><m:endChr m:val="${escXml(end)}"/></m:dPr><m:e>${this.parseSubExpr(inner)}</m:e></m:d>`;
  }

  private parseAtom(): string {
    this.skipSpaces();
    if (this.eof()) return '';

    const ch = this.peek();
    if (ch === '{') {
      const inner = this.readBalanced('{', '}');
      return this.parseSubExpr(inner);
    }

    if (ch === '\\') {
      const cmd = this.readCommand();

      if (cmd === 'frac' || cmd === 'dfrac' || cmd === 'tfrac') {
        const num = this.readGroupOrAtomRaw();
        const den = this.readGroupOrAtomRaw();
        return `<m:f><m:num>${this.parseSubExpr(num)}</m:num><m:den>${this.parseSubExpr(den)}</m:den></m:f>`;
      }

      if (cmd === 'binom') {
        const num = this.readGroupOrAtomRaw();
        const den = this.readGroupOrAtomRaw();
        return `<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr><m:e><m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>${this.parseSubExpr(num)}</m:num><m:den>${this.parseSubExpr(den)}</m:den></m:f></m:e></m:d>`;
      }

      if (cmd === 'sqrt') {
        this.skipSpaces();
        let deg = '';
        if (this.peek() === '[') {
          deg = this.readBalanced('[', ']');
        }
        const body = this.readGroupOrAtomRaw();
        if (deg) {
          return `<m:rad><m:deg>${this.parseSubExpr(deg)}</m:deg><m:e>${this.parseSubExpr(body)}</m:e></m:rad>`;
        }
        return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${this.parseSubExpr(body)}</m:e></m:rad>`;
      }

      if (NARY_OPS[cmd]) {
        const op = NARY_OPS[cmd];
        let subRaw = '';
        let supRaw = '';
        for (let k = 0; k < 2; k++) {
          this.skipSpaces();
          if (this.peek() === '_' && !subRaw) {
            this.pos++;
            subRaw = this.readGroupOrAtomRaw();
          } else if (this.peek() === '^' && !supRaw) {
            this.pos++;
            supRaw = this.readGroupOrAtomRaw();
          } else {
            break;
          }
        }
        const subHide = subRaw ? '' : '<m:subHide m:val="1"/>';
        const supHide = supRaw ? '' : '<m:supHide m:val="1"/>';
        const subXml = subRaw ? `<m:sub>${this.parseSubExpr(subRaw)}</m:sub>` : '<m:sub/>';
        const supXml = supRaw ? `<m:sup>${this.parseSubExpr(supRaw)}</m:sup>` : '<m:sup/>';
        // Read remaining operand of the n-ary expression cleanly as a single term/group
        const operand = this.parseAtomWithScripts();
        return `<m:nary><m:naryPr><m:chr m:val="${escXml(op.chr)}"/><m:limLoc m:val="${op.limLoc}"/>${subHide}${supHide}</m:naryPr>${subXml}${supXml}<m:e>${operand}</m:e></m:nary>`;
      }

      if (ACCENT_CMDS[cmd]) {
        const inner = this.readGroupOrAtomRaw();
        return `<m:acc><m:accPr><m:chr m:val="${ACCENT_CMDS[cmd]}"/></m:accPr><m:e>${this.parseSubExpr(inner)}</m:e></m:acc>`;
      }

      if (cmd === 'underline') {
        const inner = this.readGroupOrAtomRaw();
        return `<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${this.parseSubExpr(inner)}</m:e></m:bar>`;
      }

      if (cmd === 'mathrm' || cmd === 'text' || cmd === 'operatorname') {
        const inner = this.readGroupOrAtomRaw();
        return mRun(inner, true);
      }

      if (cmd === 'mathbf' || cmd === 'boldsymbol' || cmd === 'bm') {
        const inner = this.readGroupOrAtomRaw();
        return `<m:r><m:rPr><m:sty m:val="b"/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Cambria Math"/></w:rPr><m:t xml:space="preserve">${escXml(inner)}</m:t></m:r>`;
      }

      if (cmd === 'left') {
        return this.parseLeftRightDelimiter();
      }

      if (cmd === 'begin') {
        const env = this.readBalanced('{', '}');
        return this.parseMatrixEnv(env);
      }

      if (cmd === 'tag') {
        // Handled at outer block level; skip if encountered inside
        this.readGroupOrAtomRaw();
        return '';
      }

      if (UPRIGHT_FUNCS.has(cmd)) {
        return mRun(cmd, true);
      }

      if (GREEK_AND_SYMBOLS[cmd] !== undefined) {
        return mRun(GREEK_AND_SYMBOLS[cmd], false);
      }

      return mRun(cmd, true);
    }

    // Consume a number or single character
    if (/\d/.test(ch)) {
      const start = this.pos;
      while (!this.eof() && /[\d.]/.test(this.peek())) this.pos++;
      return mRun(this.src.slice(start, this.pos), true);
    }

    this.pos++;
    const isNormal = /[=+\-*/(),;:\[\]|<>!]/.test(ch);
    return mRun(ch === '-' ? '−' : ch, isNormal);
  }

  private parseAtomWithScripts(): string {
    const base = this.parseAtom();
    if (!base) return '';

    let subRaw = '';
    let supRaw = '';
    for (let i = 0; i < 2; i++) {
      this.skipSpaces();
      if (this.peek() === '_' && !subRaw) {
        this.pos++;
        subRaw = this.readGroupOrAtomRaw();
      } else if (this.peek() === '^' && !supRaw) {
        this.pos++;
        supRaw = this.readGroupOrAtomRaw();
      } else {
        break;
      }
    }

    if (subRaw && supRaw) {
      return `<m:sSubSup><m:e>${base}</m:e><m:sub>${this.parseSubExpr(subRaw)}</m:sub><m:sup>${this.parseSubExpr(supRaw)}</m:sup></m:sSubSup>`;
    }
    if (supRaw) {
      return `<m:sSup><m:e>${base}</m:e><m:sup>${this.parseSubExpr(supRaw)}</m:sup></m:sSup>`;
    }
    if (subRaw) {
      return `<m:sSub><m:e>${base}</m:e><m:sub>${this.parseSubExpr(subRaw)}</m:sub></m:sSub>`;
    }
    return base;
  }

  parseSequence(): string {
    const parts: string[] = [];
    while (!this.eof()) {
      this.skipSpaces();
      if (this.eof()) break;
      const before = this.pos;
      const piece = this.parseAtomWithScripts();
      if (piece) parts.push(piece);
      if (this.pos === before) {
        // Safety guard against infinite loop
        this.pos++;
      }
    }
    return parts.join('');
  }
}

export function latexToOmmlInline(latex: string): string {
  const inner = new LatexParser(latex).parseSequence();
  return `<m:oMath>${inner}</m:oMath>`;
}

export function latexToOmmlBlockParagraph(latex: string): {
  ommlXml: string;
  tagNumber?: string;
} {
  let cleaned = latex.trim();
  let tagNumber: string | undefined;
  const tagMatch = /\\tag\{([^}]+)\}/.exec(cleaned);
  if (tagMatch) {
    tagNumber = tagMatch[1].trim();
    cleaned = cleaned.replace(tagMatch[0], '').trim();
  }
  const inner = new LatexParser(cleaned).parseSequence();
  return {
    ommlXml: `<m:oMath>${inner}</m:oMath>`,
    tagNumber,
  };
}
