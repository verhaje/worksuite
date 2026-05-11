/**
 * Converts an OMML (Office Math Markup Language) m:oMath element to a MathML string.
 *
 * Supported constructs:
 *   m:r / m:t          — math text runs
 *   m:f                — fraction (mfrac)
 *   m:rad              — radical (msqrt / mroot)
 *   m:sSup             — superscript (msup)
 *   m:sSub             — subscript (msub)
 *   m:sSubSup          — subscript+superscript (msubsup)
 *   m:nary             — n-ary operator (∑ ∫ ∏ …) with limits (munderover / mover / munder)
 *   m:d                — delimiter — parentheses, brackets, etc. (mrow with mo fences)
 *   m:acc              — accent (mover)
 *   m:bar              — over/under bar (mover / munder)
 *   m:func             — named function (mrow)
 *   m:groupChr         — group-character accent (mover)
 *   m:limUpp / m:limLow — limits (mover / munder)
 *   m:m / m:mr / m:e  — matrix (mtable)
 *   m:oMath            — root: wraps output in <math>
 */

const OMML_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

const children = (el: Element): Element[] =>
  Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);

const childrenNamed = (el: Element, local: string): Element[] =>
  children(el).filter((c) => c.localName === local && c.namespaceURI === OMML_NS);

const firstNamed = (el: Element, local: string): Element | null =>
  childrenNamed(el, local)[0] ?? null;

/** Escape text for safe MathML text nodes. */
const escapeXml = (s: string): string =>
  s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Convert a single OMML node to its MathML fragment. */
function convertNode(el: Element): string {
  const local = el.localName;

  switch (local) {
    case 'oMath': {
      const inner = children(el).map(convertNode).join('');
      return `<math xmlns="http://www.w3.org/1998/Math/MathML">${inner}</math>`;
    }

    case 'r': {
      const tEl = firstNamed(el, 't');
      if (!tEl) return '';
      const rPr = firstNamed(el, 'rPr');
      const isNor = rPr ? firstNamed(rPr, 'nor') !== null : false;
      const text = escapeXml(tEl.textContent ?? '');
      // Normal text (not math italic) → mtext; otherwise mi/mn/mo heuristic
      if (isNor) return `<mtext>${text}</mtext>`;
      if (/^\d+(\.\d+)?$/.test(text)) return `<mn>${text}</mn>`;
      if (/^[+\-=<>×÷±·•°∞√∑∏∫∂∇∆≤≥≠≈~!@#%^&*|\/\\,;:?]$/.test(text)) return `<mo>${text}</mo>`;
      if (text.length === 1) return `<mi>${text}</mi>`;
      return `<mi mathvariant="normal">${text}</mi>`;
    }

    case 'f': {
      const num = firstNamed(el, 'num');
      const den = firstNamed(el, 'den');
      const numMl = num ? children(num).map(convertNode).join('') : '';
      const denMl = den ? children(den).map(convertNode).join('') : '';
      return `<mfrac><mrow>${numMl}</mrow><mrow>${denMl}</mrow></mfrac>`;
    }

    case 'rad': {
      const radPr = firstNamed(el, 'radPr');
      const hideDeglEl = radPr ? firstNamed(radPr, 'degHide') : null;
      const hideDeg = hideDeglEl
        ? (hideDeglEl.getAttributeNS(OMML_NS, 'val') ?? '1') !== '0'
        : false;
      const degEl = firstNamed(el, 'deg');
      const eEl = firstNamed(el, 'e');
      const degMl = degEl ? children(degEl).map(convertNode).join('') : '';
      const baseMl = eEl ? children(eEl).map(convertNode).join('') : '';
      if (hideDeg || !degMl.trim()) return `<msqrt><mrow>${baseMl}</mrow></msqrt>`;
      return `<mroot><mrow>${baseMl}</mrow><mrow>${degMl}</mrow></mroot>`;
    }

    case 'sSup': {
      const eEl = firstNamed(el, 'e');
      const supEl = firstNamed(el, 'sup');
      const baseMl = eEl ? children(eEl).map(convertNode).join('') : '';
      const supMl = supEl ? children(supEl).map(convertNode).join('') : '';
      return `<msup><mrow>${baseMl}</mrow><mrow>${supMl}</mrow></msup>`;
    }

    case 'sSub': {
      const eEl = firstNamed(el, 'e');
      const subEl = firstNamed(el, 'sub');
      const baseMl = eEl ? children(eEl).map(convertNode).join('') : '';
      const subMl = subEl ? children(subEl).map(convertNode).join('') : '';
      return `<msub><mrow>${baseMl}</mrow><mrow>${subMl}</mrow></msub>`;
    }

    case 'sSubSup': {
      const eEl = firstNamed(el, 'e');
      const subEl = firstNamed(el, 'sub');
      const supEl = firstNamed(el, 'sup');
      const baseMl = eEl ? children(eEl).map(convertNode).join('') : '';
      const subMl = subEl ? children(subEl).map(convertNode).join('') : '';
      const supMl = supEl ? children(supEl).map(convertNode).join('') : '';
      return `<msubsup><mrow>${baseMl}</mrow><mrow>${subMl}</mrow><mrow>${supMl}</mrow></msubsup>`;
    }

    case 'nary': {
      const naryPr = firstNamed(el, 'naryPr');
      const chr = naryPr ? firstNamed(naryPr, 'chr') : null;
      const limLoc = naryPr ? firstNamed(naryPr, 'limLoc') : null;
      const limLocVal = limLoc?.getAttributeNS(OMML_NS, 'val') ?? 'undOvr';
      const subHide = naryPr ? firstNamed(naryPr, 'subHide') : null;
      const supHide = naryPr ? firstNamed(naryPr, 'supHide') : null;
      const op = chr?.getAttributeNS(OMML_NS, 'val') ?? '∑';
      const subEl = firstNamed(el, 'sub');
      const supEl = firstNamed(el, 'sup');
      const eEl = firstNamed(el, 'e');
      const subMl = subEl && subHide?.getAttributeNS(OMML_NS, 'val') !== '1'
        ? children(subEl).map(convertNode).join('') : '';
      const supMl = supEl && supHide?.getAttributeNS(OMML_NS, 'val') !== '1'
        ? children(supEl).map(convertNode).join('') : '';
      const bodyMl = eEl ? children(eEl).map(convertNode).join('') : '';
      const opMo = `<mo>${escapeXml(op)}</mo>`;

      if (limLocVal === 'subSup' || limLocVal === 'undOvr') {
        if (subMl && supMl) return `<munderover>${opMo}<mrow>${subMl}</mrow><mrow>${supMl}</mrow></munderover><mrow>${bodyMl}</mrow>`;
        if (subMl) return `<munder>${opMo}<mrow>${subMl}</mrow></munder><mrow>${bodyMl}</mrow>`;
        if (supMl) return `<mover>${opMo}<mrow>${supMl}</mrow></mover><mrow>${bodyMl}</mrow>`;
      }
      // subscript/superscript on operator itself
      if (subMl && supMl) return `<msubsup>${opMo}<mrow>${subMl}</mrow><mrow>${supMl}</mrow></msubsup><mrow>${bodyMl}</mrow>`;
      if (subMl) return `<msub>${opMo}<mrow>${subMl}</mrow></msub><mrow>${bodyMl}</mrow>`;
      if (supMl) return `<msup>${opMo}<mrow>${supMl}</mrow></msup><mrow>${bodyMl}</mrow>`;
      return `${opMo}<mrow>${bodyMl}</mrow>`;
    }

    case 'd': {
      const dPr = firstNamed(el, 'dPr');
      const begChr = dPr ? firstNamed(dPr, 'begChr') : null;
      const endChr = dPr ? firstNamed(dPr, 'endChr') : null;
      const sepChr = dPr ? firstNamed(dPr, 'sepChr') : null;
      const beg = escapeXml(begChr?.getAttributeNS(OMML_NS, 'val') ?? '(');
      const end = escapeXml(endChr?.getAttributeNS(OMML_NS, 'val') ?? ')');
      const sep = escapeXml(sepChr?.getAttributeNS(OMML_NS, 'val') ?? ',');
      const eEls = childrenNamed(el, 'e');
      const parts = eEls.map((e) => `<mrow>${children(e).map(convertNode).join('')}</mrow>`).join(`<mo>${sep}</mo>`);
      return `<mrow><mo>${beg}</mo>${parts}<mo>${end}</mo></mrow>`;
    }

    case 'acc': {
      const accPr = firstNamed(el, 'accPr');
      const chr = accPr ? firstNamed(accPr, 'chr') : null;
      const accent = escapeXml(chr?.getAttributeNS(OMML_NS, 'val') ?? '\u0302'); // default: combining circumflex
      const eEl = firstNamed(el, 'e');
      const baseMl = eEl ? children(eEl).map(convertNode).join('') : '';
      return `<mover accent="true"><mrow>${baseMl}</mrow><mo>${accent}</mo></mover>`;
    }

    case 'bar': {
      const barPr = firstNamed(el, 'barPr');
      const pos = barPr ? firstNamed(barPr, 'pos') : null;
      const posVal = pos?.getAttributeNS(OMML_NS, 'val') ?? 'top';
      const eEl = firstNamed(el, 'e');
      const baseMl = eEl ? children(eEl).map(convertNode).join('') : '';
      if (posVal === 'bot') return `<munder><mrow>${baseMl}</mrow><mo stretchy="true">&#x332;</mo></munder>`;
      return `<mover><mrow>${baseMl}</mrow><mo stretchy="true">&#xAF;</mo></mover>`;
    }

    case 'func': {
      const fnEl = firstNamed(el, 'fName');
      const eEl = firstNamed(el, 'e');
      const fnMl = fnEl ? children(fnEl).map(convertNode).join('') : '';
      const argMl = eEl ? children(eEl).map(convertNode).join('') : '';
      return `<mrow>${fnMl}<mo>&#x2061;</mo><mrow>${argMl}</mrow></mrow>`;
    }

    case 'limUpp': {
      const eEl = firstNamed(el, 'e');
      const limEl = firstNamed(el, 'lim');
      const baseMl = eEl ? children(eEl).map(convertNode).join('') : '';
      const limMl = limEl ? children(limEl).map(convertNode).join('') : '';
      return `<mover><mrow>${baseMl}</mrow><mrow>${limMl}</mrow></mover>`;
    }

    case 'limLow': {
      const eEl = firstNamed(el, 'e');
      const limEl = firstNamed(el, 'lim');
      const baseMl = eEl ? children(eEl).map(convertNode).join('') : '';
      const limMl = limEl ? children(limEl).map(convertNode).join('') : '';
      return `<munder><mrow>${baseMl}</mrow><mrow>${limMl}</mrow></munder>`;
    }

    case 'groupChr': {
      const groupChrPr = firstNamed(el, 'groupChrPr');
      const chr = groupChrPr ? firstNamed(groupChrPr, 'chr') : null;
      const pos = groupChrPr ? firstNamed(groupChrPr, 'pos') : null;
      const accent = escapeXml(chr?.getAttributeNS(OMML_NS, 'val') ?? '\u23DF');
      const posVal = pos?.getAttributeNS(OMML_NS, 'val') ?? 'bot';
      const eEl = firstNamed(el, 'e');
      const baseMl = eEl ? children(eEl).map(convertNode).join('') : '';
      if (posVal === 'top') return `<mover accent="true"><mrow>${baseMl}</mrow><mo>${accent}</mo></mover>`;
      return `<munder accentunder="true"><mrow>${baseMl}</mrow><mo>${accent}</mo></munder>`;
    }

    case 'm': {
      // Matrix
      const rows = childrenNamed(el, 'mr').map((mr) => {
        const cells = childrenNamed(mr, 'e').map(
          (e) => `<mtd><mrow>${children(e).map(convertNode).join('')}</mrow></mtd>`,
        ).join('');
        return `<mtr>${cells}</mtr>`;
      }).join('');
      return `<mtable>${rows}</mtable>`;
    }

    case 'eqArr': {
      // Equation array — treat as mtable with single column
      const eEls = childrenNamed(el, 'e');
      const rows = eEls.map(
        (e) => `<mtr><mtd><mrow>${children(e).map(convertNode).join('')}</mrow></mtd></mtr>`,
      ).join('');
      return `<mtable>${rows}</mtable>`;
    }

    case 'phant': {
      // Phantom (for alignment spacing) — render content invisibly
      const eEl = firstNamed(el, 'e');
      const inner = eEl ? children(eEl).map(convertNode).join('') : '';
      return `<mphantom><mrow>${inner}</mrow></mphantom>`;
    }

    case 'sPre': {
      // Pre-sub/superscript (like tensor notation)
      const subEl = firstNamed(el, 'sub');
      const supEl = firstNamed(el, 'sup');
      const eEl = firstNamed(el, 'e');
      const subMl = subEl ? children(subEl).map(convertNode).join('') : '';
      const supMl = supEl ? children(supEl).map(convertNode).join('') : '';
      const baseMl = eEl ? children(eEl).map(convertNode).join('') : '';
      return `<mmultiscripts><mrow>${baseMl}</mrow><none/><none/><mprescripts/><mrow>${subMl}</mrow><mrow>${supMl}</mrow></mmultiscripts>`;
    }

    case 'box': {
      const eEl = firstNamed(el, 'e');
      const inner = eEl ? children(eEl).map(convertNode).join('') : '';
      return `<menclose notation="box"><mrow>${inner}</mrow></menclose>`;
    }

    default: {
      // Unknown element — recurse into children so nested content is preserved
      const inner = children(el).map(convertNode).join('');
      if (inner) return `<mrow>${inner}</mrow>`;
      return '';
    }
  }
}

/**
 * Converts an `m:oMath` DOM element to a MathML string.
 * If `isDisplay` is true, wraps in a block-display `<math display="block">`.
 */
export function ommlToMathML(oMath: Element, isDisplay = false): string {
  const inner = children(oMath).map(convertNode).join('');
  const display = isDisplay ? ' display="block"' : '';
  return `<math xmlns="http://www.w3.org/1998/Math/MathML"${display}>${inner}</math>`;
}
