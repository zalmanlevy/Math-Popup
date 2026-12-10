// Word-style list model shared by the editor (popup.ts) and the overlay's
// hanging indent (highlighter.ts), so every build — desktop, web and iOS —
// numbers lists the same way.
//
// Recognised markers: a "-", "*" or "+" bullet, a number ("1." / "1)") or a
// letter ("a." / "B)", and "aa." … after "z.", Word-style). A real list item
// needs a space after the marker ("- x", "1. ", "a) x"); the one exception is a
// bare "1." / "1)" (number + delimiter, nothing else), which starts a numbered
// list. Letters never get that exception, so "e.g." or "A." alone are text. This
// keeps "-word", "*bold*" and decimals like "1.5" from being treated as lists.
//
// Nesting is by indentation (Tab adds LIST_INDENT). Numbered levels alternate
// like Word's multilevel list: 1. → a. → 1. → a. … Each level counts on its
// own, so leaving a sub-list (Shift+Tab, or Enter on an empty sub-item) picks
// the parent's number chain back up where it left off.

export const LIST_INDENT = '  ';

export interface ListMarker {
  indent: string;
  bullet?: string;      // "-", "*" or "+"
  num?: string;         // ordinal text: digits ("12") or letters ("b", "AA")
  delim?: string;       // "." or ")"
  spaceAfter: string;
  content: string;
  markerLen: number;    // columns up to the content (indent + marker + gap [+ task box])
  task?: string;
  taskSpaceAfter?: string;
}

// Groups: 1 indent, 2 bullet, 3 ordinal (digits, or one letter repeated up to 3x),
// 4 that letter, 5 delimiter, 6 gap, 7 content.
const LIST_RE = /^(\s*)(?:([-*+])|(\d+|([a-zA-Z])\4{0,2})([.)]))(\s*)(.*)$/;

export function parseListLine(line: string): ListMarker | null {
  const m = LIST_RE.exec(line);
  if (!m) return null;
  const [, indent, bullet, num, letter, delim, spaceAfter, content] = m;
  const hasContent = content.trim().length > 0;
  if (spaceAfter.length === 0 && !(num && !letter && !hasContent)) return null;
  const markerLen = indent.length + (bullet ? bullet.length : num!.length + delim!.length) + spaceAfter.length;
  const taskMatch = bullet ? /^(\[[ xX]\])(\s*)(.*)$/.exec(content) : null;
  return taskMatch
    ? { indent, bullet, num, delim, spaceAfter, content: taskMatch[3], markerLen: markerLen + taskMatch[1].length + taskMatch[2].length, task: taskMatch[1], taskSpaceAfter: taskMatch[2] }
    : { indent, bullet, num, delim, spaceAfter, content, markerLen };
}

// ---- ordinals ----

type OrdKind = 'num' | 'lower' | 'upper';

function ordKind(num: string): OrdKind {
  if (/^\d/.test(num)) return 'num';
  return num === num.toLowerCase() ? 'lower' : 'upper';
}

function ordValue(num: string): number {
  if (/^\d/.test(num)) return parseInt(num, 10);
  const idx = num.toLowerCase().charCodeAt(0) - 97;      // a → 0
  return (num.length - 1) * 26 + idx + 1;                // a=1 … z=26, aa=27 …
}

function formatOrd(kind: OrdKind, value: number): string {
  if (kind === 'num') return String(Math.max(0, value));
  const v = Math.max(1, value);
  const s = String.fromCharCode(97 + ((v - 1) % 26)).repeat(Math.floor((v - 1) / 26) + 1);
  return kind === 'upper' ? s.toUpperCase() : s;
}

/** The marker the next item after `mk` gets on Enter (same level). */
export function nextMarker(mk: ListMarker): string {
  if (mk.task) return `${mk.bullet} [ ] `;
  if (mk.bullet) return `${mk.bullet} `;
  return `${formatOrd(ordKind(mk.num!), ordValue(mk.num!) + 1)}${mk.delim} `;
}

// ---- structure ----

function indentCols(indent: string): number {
  let n = 0;
  for (const ch of indent) n += ch === '\t' ? LIST_INDENT.length : 1;
  return n;
}

/** [start, end) of the run of consecutive list lines containing line i. */
export function listBlockAt(lines: string[], i: number): [number, number] {
  let s = i, e = i + 1;
  while (s > 0 && parseListLine(lines[s - 1])) s--;
  while (e < lines.length && parseListLine(lines[e])) e++;
  return [s, e];
}

// Within the block, the nearest previous item at the same indent before reaching
// a shallower one (its previous sibling), and the nearest shallower one (its parent).
function relatives(lines: string[], i: number, blockStart: number): { sib: number; parent: number } {
  const mk = parseListLine(lines[i]);
  if (!mk) return { sib: -1, parent: -1 };
  const w = indentCols(mk.indent);
  let sib = -1;
  for (let j = i - 1; j >= blockStart; j--) {
    const p = parseListLine(lines[j]);
    if (!p) break;
    const pw = indentCols(p.indent);
    if (pw < w) return { sib, parent: j };
    if (pw === w && sib < 0) sib = j;    // deeper lines in between are its children
  }
  return { sib, parent: -1 };
}

function depthOf(lines: string[], i: number, blockStart: number): number {
  let d = 0;
  let cur = i;
  for (;;) {
    const { parent } = relatives(lines, cur, blockStart);
    if (parent < 0) {
      const mk = parseListLine(lines[cur]);
      return d + (mk ? Math.floor(indentCols(mk.indent) / LIST_INDENT.length) : 0);
    }
    d++;
    cur = parent;
  }
}

function withOrd(line: string, mk: ListMarker, ord: string): string {
  const at = mk.indent.length;
  return line.slice(0, at) + ord + line.slice(at + mk.num!.length);
}

/**
 * After line i moved to another level (Tab / Shift+Tab / Enter on an empty
 * sub-item), give a numbered/lettered item the style of its new level: it
 * continues an existing sibling run, or else starts one whose style alternates
 * with its parent's (1. ↔ a.), falling back to depth (even = 1., odd = a.).
 * Bullets are left alone. The count itself is fixed up by renumberFrom.
 */
export function relevelLine(lines: string[], i: number): void {
  const mk = parseListLine(lines[i]);
  if (!mk || !mk.num) return;
  const [blockStart] = listBlockAt(lines, i);
  const { sib, parent } = relatives(lines, i, blockStart);
  const sibMk = sib >= 0 ? parseListLine(lines[sib]) : null;
  const parMk = parent >= 0 ? parseListLine(lines[parent]) : null;
  let kind: OrdKind;
  if (sibMk?.num) kind = ordKind(sibMk.num);
  else if (parMk?.num) kind = ordKind(parMk.num) === 'num' ? 'lower' : 'num';
  else kind = depthOf(lines, i, blockStart) % 2 === 0 ? 'num' : 'lower';
  if (ordKind(mk.num) === kind) return;
  lines[i] = withOrd(lines[i], mk, formatOrd(kind, 1));
}

/**
 * Renumber numbered/lettered items from line `from` to the end of its list
 * block, Word-style: each item follows its previous sibling (+1), and the first
 * item of a nested level restarts at 1 / a. A top-level run keeps its own start
 * number (so a list may begin at 5.). Lines above `from` are context only.
 * Mutates `lines` (only markers change; the line count never does).
 */
export function renumberFrom(lines: string[], from: number): void {
  if (from < 0 || from >= lines.length || !parseListLine(lines[from])) return;
  const [blockStart, blockEnd] = listBlockAt(lines, from);
  const stack: Array<{ w: number; mk: ListMarker }> = [];
  for (let i = blockStart; i < blockEnd; i++) {
    let mk = parseListLine(lines[i])!;
    const w = indentCols(mk.indent);
    while (stack.length && stack[stack.length - 1].w > w) stack.pop();
    const top = stack[stack.length - 1];
    const sib = top && top.w === w ? top.mk : null;
    const hasParent = sib ? stack.length > 1 : !!top;
    if (i >= from && mk.num) {
      const kind = ordKind(mk.num);
      let want: number | null = null;
      if (sib?.num && ordKind(sib.num) === kind) want = ordValue(sib.num) + 1;
      else if (!sib && hasParent) want = 1;
      if (want !== null) {
        const ord = formatOrd(kind, want);
        if (ord !== mk.num) {
          lines[i] = withOrd(lines[i], mk, ord);
          mk = parseListLine(lines[i])!;
        }
      }
    }
    if (sib) stack[stack.length - 1] = { w, mk };
    else stack.push({ w, mk });
  }
}

/** Indent (or outdent) one list line by one level. Returns the new line. */
export function shiftLine(line: string, outdent: boolean): string {
  if (!outdent) return LIST_INDENT + line;
  let r = 0;
  if (line[0] === '\t') r = 1; else while (r < LIST_INDENT.length && line[r] === ' ') r++;
  return line.slice(r);
}
