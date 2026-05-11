// text.ts - Text and string manipulation functions

import { ERRORS } from '../Errors';
import type { BuiltinFunction } from '../../types';

// ─── Excel Number-Format Engine ─────────────────────────────────────────────

const _ML = ['January','February','March','April','May','June',
             'July','August','September','October','November','December'];
const _MS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const _DL = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
const _DS = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];

/** Split format string into sections by unquoted semicolons. */
function _sections(fmt: string): string[] {
  const out: string[] = [];
  let cur = '', q = false;
  for (let i = 0; i < fmt.length; i++) {
    const c = fmt[i];
    if (c === '"') { q = !q; cur += c; }
    else if (c === '\\') { cur += c + (fmt[++i] ?? ''); }
    else if (c === ';' && !q) { out.push(cur); cur = ''; }
    else cur += c;
  }
  return [...out, cur];
}

/** Skeleton: strip literals ("…" \\x […] _x *x) — returns only format-code chars. */
function _skel(sec: string): string {
  let out = '', q = false;
  for (let i = 0; i < sec.length; i++) {
    const c = sec[i];
    if (c === '"')  { q = !q; }
    else if (c === '[') { while (i < sec.length && sec[i] !== ']') i++; }
    else if (c === '\\') { i++; }
    else if (c === '_') { i++; }
    else if (c === '*') { i++; }
    else if (!q) out += c;
  }
  return out;
}

function _isDate(sec: string): boolean {
  const sk = _skel(sec);
  return /[ydhYDH]/.test(sk) || /am\/pm|a\/p/i.test(sk);
}

function _serial(n: number) {
  const d = new Date(Math.round((n - 25569) * 86400000));
  return { y: d.getUTCFullYear(), mo: d.getUTCMonth() + 1, d: d.getUTCDate(),
           h: d.getUTCHours(), mi: d.getUTCMinutes(), s: d.getUTCSeconds(), wd: d.getUTCDay() };
}

function _fmtDate(serial: number, sec: string): string {
  const p = _serial(serial);
  const sl = sec.toLowerCase();
  const hasAm = sl.includes('am/pm') || sl.includes('a/p');
  let h = p.h;
  let amStr = hasAm ? (h < 12 ? 'AM' : 'PM') : '';
  if (hasAm) h = h % 12 || 12;

  let r = '', i = 0, pH = false; // pH = prevWasHour
  while (i < sec.length) {
    const c = sec[i];
    const lo = sec.slice(i).toLowerCase();
    if (c === '"') {
      i++;
      while (i < sec.length && sec[i] !== '"') r += sec[i++];
      i++;
    } else if (c === '\\') { r += sec[++i] ?? ''; i++; }
    else if (c === '_')   { r += ' '; i += 2; }
    else if (c === '*')   { i += 2; }
    else if (c === '[')   { while (i < sec.length && sec[i] !== ']') i++; i++; }
    else if (lo.startsWith('am/pm')) { r += amStr; i += 5; pH = false; }
    else if (lo.startsWith('a/p'))  { r += amStr[0] ?? ''; i += 3; pH = false; }
    else if (lo.startsWith('yyyy')) { r += String(p.y).padStart(4,'0'); i+=4; pH=false; }
    else if (lo.startsWith('yyy'))  { r += String(p.y).padStart(4,'0'); i+=3; pH=false; }
    else if (lo.startsWith('yy'))   { r += String(p.y%100).padStart(2,'0'); i+=2; pH=false; }
    else if (lo.startsWith('y'))    { r += String(p.y); i+=1; pH=false; }
    else if (lo.startsWith('dddd')) { r += _DL[p.wd]; i+=4; pH=false; }
    else if (lo.startsWith('ddd'))  { r += _DS[p.wd]; i+=3; pH=false; }
    else if (lo.startsWith('dd'))   { r += String(p.d).padStart(2,'0'); i+=2; pH=false; }
    else if (lo.startsWith('d'))    { r += String(p.d); i+=1; pH=false; }
    else if (lo.startsWith('hh'))   { r += String(h).padStart(2,'0'); i+=2; pH=true; }
    else if (lo.startsWith('h'))    { r += String(h); i+=1; pH=true; }
    else if (lo.startsWith('ss'))   { r += String(p.s).padStart(2,'0'); i+=2; pH=false; }
    else if (lo.startsWith('s'))    { r += String(p.s); i+=1; pH=false; }
    else if (lo.startsWith('mmmm')) {
      r += pH ? String(p.mi).padStart(4,'0') : _ML[p.mo-1]; i+=4; pH=false;
    } else if (lo.startsWith('mmm')) {
      r += pH ? String(p.mi).padStart(3,'0') : _MS[p.mo-1]; i+=3; pH=false;
    } else if (lo.startsWith('mm')) {
      r += pH ? String(p.mi).padStart(2,'0') : String(p.mo).padStart(2,'0'); i+=2; pH=false;
    } else if (lo.startsWith('m')) {
      r += pH ? String(p.mi) : String(p.mo); i+=1; pH=false;
    } else { r += c; i++; /* literal: preserve pH for colon-separated h:mm */ }
  }
  return r;
}

/** Inject formatted number into a section, outputting literals as-is. */
function _inject(sec: string, numStr: string): string {
  let r = '', i = 0, done = false;
  while (i < sec.length) {
    const c = sec[i];
    if (c === '"') {
      i++; // skip opening quote
      while (i < sec.length && sec[i] !== '"') r += sec[i++];
      if (i < sec.length) i++; // skip closing quote
    } else if (c === '\\') { r += sec[i+1] ?? ''; i += 2; }
    else if (c === '_')  { r += ' '; i += 2; }
    else if (c === '*')  { i += 2; }
    else if (c === '[')  { while (i < sec.length && sec[i] !== ']') i++; i++; }
    else if (c === '%')  { r += '%'; i++; } // literal % after numeric block
    else if (!done && (c === '0' || c === '#' || c === '.' || c === ',' || c === '?')) {
      // inject numStr and skip the entire numeric block (including E+/E-)
      r += numStr; done = true; i++;
      while (i < sec.length) {
        const c2 = sec[i];
        if (c2 === '0' || c2 === '#' || c2 === '.' || c2 === ',' || c2 === '?') { i++; }
        else if ((c2 === 'E' || c2 === 'e') && (sec[i+1] === '+' || sec[i+1] === '-')) {
          i += 2;
          while (i < sec.length && (sec[i] === '0' || sec[i] === '#')) i++;
        } else break;
      }
    } else { r += c; i++; }
  }
  // Only append numStr if the section actually contains digit placeholders
  if (!done && /[0#?]/.test(_skel(sec))) r += numStr;
  return r;
}

function _fmtNum(val: number, sec: string, rawText: string): string {
  if (sec.includes('@')) return sec.replace(/@/g, rawText);

  const sk = _skel(sec);
  const hasPct = sk.includes('%');
  const n = hasPct ? val * 100 : val;
  const absN = Math.abs(n);
  const isNeg = n < 0;

  // Scientific notation
  const sciPat = /([0#?]+)\.?([0#?]*)[Ee]([+-])([0#?]+)/;
  if (sciPat.test(sk)) {
    const m = sciPat.exec(sk)!;
    const decDig  = (m[2].match(/[0#?]/g) || []).length;
    const expMin  = Math.max((m[4].match(/0/g) || []).length, 1);
    const expSign = m[3] as '+' | '-';
    if (absN === 0) {
      const es = expSign === '+' ? '+' : '';
      const prefix = isNeg ? '-' : '';
      return `${prefix}0${decDig ? '.' + '0'.repeat(decDig) : ''}E${es}${'0'.padStart(expMin, '0')}`;
    }
    const exp = Math.floor(Math.log10(absN));
    const mant = absN / Math.pow(10, exp);
    const es2 = exp >= 0 ? (expSign === '+' ? '+' : '') : '-';
    const numStr2 = (isNeg ? '-' : '') + mant.toFixed(decDig) + 'E' + es2 + String(Math.abs(exp)).padStart(expMin, '0');
    return _inject(sec, numStr2);
  }

  // Regular number
  const dotIdx  = sk.indexOf('.');
  const intSk   = dotIdx === -1 ? sk : sk.slice(0, dotIdx);
  const decSk   = dotIdx === -1 ? '' : sk.slice(dotIdx + 1);

  const hasThous  = /[#0],[#0]/.test(intSk);
  const decDigits = (decSk.match(/[0#?]/g) || []).length;
  const minDec    = (decSk.match(/0/g) || []).length;
  const minInt    = (intSk.match(/0/g) || []).length;
  const allHash   = minInt === 0 && (intSk.match(/[0#?]/g) || []).length > 0;

  const rounded = parseFloat(absN.toFixed(decDigits));
  let intStr = String(Math.floor(rounded));

  if (allHash && intStr === '0') intStr = '';
  else while (intStr.length < minInt) intStr = '0' + intStr;

  let decStr = '';
  if (decDigits > 0) {
    const full = rounded.toFixed(decDigits);
    const ad   = full.includes('.') ? full.split('.')[1] : '0'.repeat(decDigits);
    // Trim trailing zeros appearing at '#' placeholder positions
    let kLen = ad.length;
    for (let di = decSk.length - 1; di >= 0 && di < ad.length; di--) {
      if (decSk[di] === '#' && ad[di] === '0') kLen = di;
      else break;
    }
    decStr = ad.slice(0, Math.max(kLen, minDec));
  }

  if (hasThous && intStr) intStr = intStr.replace(/\B(?=(\d{3})+(?!\d))/g, ',');

  const hasMinus  = sk.includes('-');
  const hasParen  = sec.includes('(') || sec.includes(')');
  const signStr   = isNeg && !hasMinus && !hasParen ? '-' : '';
  const numStr    = signStr + intStr + (decStr ? '.' + decStr : '');

  return _inject(sec, numStr);
}

/**
 * Apply an Excel-style number format string to a value.
 * Exported for use in cell renderers.
 */
export function applyExcelFormat(value: any, format: string): string {
  if (!format || format === 'General') return value === null || value === undefined ? '' : String(value);
  if (format === '@') return String(value ?? '');

  // Strip [color] / [locale] markers (preserve [h] for elapsed-hours — not yet supported)
  const fmt = format.replace(/\[(?![Hh]\s*\d*\])[^\]]*\]/g, '');
  const secs = _sections(fmt);
  const numVal = Number(value);
  const isNum = value !== null && value !== undefined && value !== '' && !Number.isNaN(numVal);

  let sec = secs[0] ?? fmt;
  let n   = numVal;

  if (isNum) {
    if (n < 0 && secs.length >= 2 && secs[1] !== '') {
      sec = secs[1];
      const sk2 = _skel(sec);
      n = (sk2.includes('-') || sk2.includes('(')) ? n : Math.abs(n);
    } else if (n === 0 && secs.length >= 3 && secs[2] !== '') {
      sec = secs[2];
    }
  } else if (secs.length >= 4 && secs[3] !== '') {
    sec = secs[3];
  }

  if (_isDate(sec)) return _fmtDate(isNum ? n : 0, sec);
  return _fmtNum(isNum ? n : 0, sec, String(value ?? ''));
}

// ─── Text Functions ────────────────────────────────────────────────────────

export function getTextFunctions(): Record<string, BuiltinFunction> {
  return {
    CONCAT: async (args) => args.map((a: any) => String(a ?? '')).join(''),
    CONCATENATE: async (args) => args.map((a: any) => String(a ?? '')).join(''),
    LEFT: async (args) => String(args[0] ?? '').slice(0, Number(args[1]) || 1),
    RIGHT: async (args) => {
      const s = String(args[0] ?? '');
      const n = Number(args[1]) || 1;
      return s.slice(-n);
    },
    MID: async (args) => {
      const s = String(args[0] ?? '');
      const start = (Number(args[1]) || 1) - 1;
      const len = Number(args[2]) || 1;
      return s.slice(start, start + len);
    },
    LEN: async (args) => String(args[0] ?? '').length,
    LOWER: async (args) => String(args[0] ?? '').toLowerCase(),
    UPPER: async (args) => String(args[0] ?? '').toUpperCase(),
    TRIM: async (args) => String(args[0] ?? '').trim(),
    TEXT: async (args) => {
      const val = args[0];
      const fmt = String(args[1] ?? '');
      if (!fmt) return String(val ?? '');
      return applyExcelFormat(val, fmt);
    },
    VALUE: async (args) => {
      const s = String(args[0] ?? '').trim();
      const n = Number(s);
      return Number.isNaN(n) ? ERRORS.VALUE : n;
    },
    SUBSTITUTE: async (args) => {
      const text = String(args[0] ?? '');
      const oldText = String(args[1] ?? '');
      const newText = String(args[2] ?? '');
      const instance = args[3] !== undefined ? Number(args[3]) : 0;
      if (oldText === '') return text;
      if (instance <= 0) return text.split(oldText).join(newText);
      let count = 0;
      let result = '';
      let pos = 0;
      while (pos < text.length) {
        const idx = text.indexOf(oldText, pos);
        if (idx === -1) { result += text.slice(pos); break; }
        count++;
        if (count === instance) {
          result += text.slice(pos, idx) + newText;
          result += text.slice(idx + oldText.length);
          break;
        }
        result += text.slice(pos, idx + oldText.length);
        pos = idx + oldText.length;
      }
      return result;
    },
    FIND: async (args) => {
      const findText = String(args[0] ?? '');
      const withinText = String(args[1] ?? '');
      const startNum = args[2] !== undefined ? Number(args[2]) : 1;
      if (startNum < 1) return ERRORS.VALUE;
      const idx = withinText.indexOf(findText, startNum - 1);
      return idx === -1 ? ERRORS.VALUE : idx + 1;
    },
    SEARCH: async (args) => {
      const findText = String(args[0] ?? '').toLowerCase();
      const withinText = String(args[1] ?? '').toLowerCase();
      const startNum = args[2] !== undefined ? Number(args[2]) : 1;
      if (startNum < 1) return ERRORS.VALUE;
      if (/[*?]/.test(findText)) {
        const esc = findText.replace(/[-\\^$+.()|[\]{}]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.');
        try {
          const re = new RegExp(esc, 'i');
          const sub = withinText.slice(startNum - 1);
          const m = re.exec(sub);
          return m ? m.index + startNum : ERRORS.VALUE;
        } catch { return ERRORS.VALUE; }
      }
      const idx = withinText.indexOf(findText, startNum - 1);
      return idx === -1 ? ERRORS.VALUE : idx + 1;
    },
    REPLACE: async (args) => {
      const oldText = String(args[0] ?? '');
      const startNum = (Number(args[1]) || 1) - 1;
      const numChars = Number(args[2]) || 0;
      const newText = String(args[3] ?? '');
      return oldText.slice(0, startNum) + newText + oldText.slice(startNum + numChars);
    },
    REPT: async (args) => {
      const text = String(args[0] ?? '');
      const times = Math.trunc(Number(args[1]) || 0);
      if (times < 0) return ERRORS.VALUE;
      if (times === 0) return '';
      return text.repeat(times);
    },
    EXACT: async (args) => String(args[0] ?? '') === String(args[1] ?? ''),
    CHAR: async (args) => {
      const n = Math.trunc(Number(args[0]));
      if (n < 1 || n > 255) return ERRORS.VALUE;
      return String.fromCharCode(n);
    },
    CODE: async (args) => {
      const s = String(args[0] ?? '');
      if (s.length === 0) return ERRORS.VALUE;
      return s.charCodeAt(0);
    },
    CLEAN: async (args) => {
      const s = String(args[0] ?? '');
      return s.replace(/[\x00-\x1F]/g, '');
    },
    PROPER: async (args) => {
      const s = String(args[0] ?? '');
      return s.replace(/\w\S*/g, (txt) => txt.charAt(0).toUpperCase() + txt.substr(1).toLowerCase());
    },
    DOLLAR: async (args) => {
      const num = Number(args[0]) || 0;
      const decimals = args[1] !== undefined ? Number(args[1]) : 2;
      const rounded = Math.round(num * Math.pow(10, decimals)) / Math.pow(10, decimals);
      const formatted = Math.abs(rounded).toLocaleString('en-US', { minimumFractionDigits: Math.max(0, decimals), maximumFractionDigits: Math.max(0, decimals) });
      return rounded < 0 ? `($${formatted})` : `$${formatted}`;
    },
    FIXED: async (args) => {
      const num = Number(args[0]) || 0;
      const decimals = args[1] !== undefined ? Number(args[1]) : 2;
      const noCommas = args[2] ? true : false;
      const rounded = Math.round(num * Math.pow(10, decimals)) / Math.pow(10, decimals);
      if (noCommas) return rounded.toFixed(Math.max(0, decimals));
      return rounded.toLocaleString('en-US', { minimumFractionDigits: Math.max(0, decimals), maximumFractionDigits: Math.max(0, decimals) });
    },
    TEXTJOIN: async (args) => {
      const delimiter = String(args[0] ?? '');
      const ignoreEmpty = args[1] ? true : false;
      const texts: string[] = [];
      for (let i = 2; i < args.length; i++) {
        const v = args[i];
        if (Array.isArray(v)) {
          for (const item of v) {
            if (ignoreEmpty && (item === '' || item === null || item === undefined)) continue;
            texts.push(String(item ?? ''));
          }
        } else {
          if (ignoreEmpty && (v === '' || v === null || v === undefined)) continue;
          texts.push(String(v ?? ''));
        }
      }
      return texts.join(delimiter);
    },
    NUMBERVALUE: async (args) => {
      let text = String(args[0] ?? '').trim();
      const decSep = args[1] !== undefined ? String(args[1]) : '.';
      const grpSep = args[2] !== undefined ? String(args[2]) : ',';
      if (grpSep) text = text.split(grpSep).join('');
      if (decSep !== '.') text = text.replace(decSep, '.');
      let pctCount = 0;
      while (text.endsWith('%')) { text = text.slice(0, -1); pctCount++; }
      const n = Number(text);
      if (Number.isNaN(n)) return ERRORS.VALUE;
      return n / Math.pow(100, pctCount);
    },
    TEXTBEFORE: async (args) => {
      const text = String(args[0] ?? '');
      const delimiter = String(args[1] ?? '');
      const instanceNum = args[2] !== undefined ? Number(args[2]) : 1;
      if (delimiter === '') return '';
      if (instanceNum === 0) return ERRORS.VALUE;
      if (instanceNum > 0) {
        let pos = -1;
        for (let i = 0; i < instanceNum; i++) {
          pos = text.indexOf(delimiter, pos + 1);
          if (pos === -1) return ERRORS.NA;
        }
        return text.slice(0, pos);
      } else {
        let pos = text.length;
        for (let i = 0; i < Math.abs(instanceNum); i++) {
          pos = text.lastIndexOf(delimiter, pos - 1);
          if (pos === -1) return ERRORS.NA;
        }
        return text.slice(0, pos);
      }
    },
    TEXTAFTER: async (args) => {
      const text = String(args[0] ?? '');
      const delimiter = String(args[1] ?? '');
      const instanceNum = args[2] !== undefined ? Number(args[2]) : 1;
      if (delimiter === '') return text;
      if (instanceNum === 0) return ERRORS.VALUE;
      if (instanceNum > 0) {
        let pos = -1;
        for (let i = 0; i < instanceNum; i++) {
          pos = text.indexOf(delimiter, pos + 1);
          if (pos === -1) return ERRORS.NA;
        }
        return text.slice(pos + delimiter.length);
      } else {
        let pos = text.length;
        for (let i = 0; i < Math.abs(instanceNum); i++) {
          pos = text.lastIndexOf(delimiter, pos - 1);
          if (pos === -1) return ERRORS.NA;
        }
        return text.slice(pos + delimiter.length);
      }
    },
    T: async (args) => {
      return typeof args[0] === 'string' ? args[0] : '';
    },
    UNICHAR: async (args) => {
      const n = Math.trunc(Number(args[0]));
      if (!Number.isFinite(n) || n < 1 || n > 1114111) return ERRORS.VALUE;
      try { return String.fromCodePoint(n); } catch { return ERRORS.VALUE; }
    },
    UNICODE: async (args) => {
      const s = String(args[0]);
      if (s.length === 0) return ERRORS.VALUE;
      return s.codePointAt(0) || ERRORS.VALUE;
    },
    TEXTSPLIT: async (args) => {
      const text = String(args[0]);
      const colDelimiter = args[1] !== undefined ? String(args[1]) : undefined;
      const rowDelimiter = args[2] !== undefined ? String(args[2]) : undefined;
      if (!colDelimiter && !rowDelimiter) return ERRORS.VALUE;
      if (colDelimiter) return text.split(colDelimiter);
      if (rowDelimiter) return text.split(rowDelimiter);
      return text.split(colDelimiter!);
    },
    VALUETOTEXT: async (args) => {
      const v = args[0];
      if (v === null || v === undefined) return '';
      return String(v);
    },
    ARRAYTOTEXT: async (args) => {
      const arr = args[0];
      if (Array.isArray(arr)) return arr.join(', ');
      return String(arr ?? '');
    },
    ENCODEURL: async (args) => {
      return encodeURIComponent(String(args[0] ?? ''));
    },
  };
}
