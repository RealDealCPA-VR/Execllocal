/**
 * Lightweight, zero-dependency Markdown parser producing a structured AST
 * so React can render it directly without dangerouslySetInnerHTML.
 */

export type InlineNode =
  | { type: "text"; text: string }
  | { type: "code"; text: string }
  | { type: "bold"; children: InlineNode[] }
  | { type: "italic"; children: InlineNode[] }
  | { type: "strike"; children: InlineNode[] }
  | { type: "link"; label: InlineNode[]; href: string }
  | { type: "break" };

export type TableAlign = "left" | "center" | "right" | null;

export type BlockNode =
  | { type: "heading"; level: 1 | 2 | 3 | 4 | 5 | 6; children: InlineNode[] }
  | { type: "paragraph"; children: InlineNode[] }
  | { type: "code"; lang: string; code: string }
  | { type: "blockquote"; children: BlockNode[] }
  | { type: "list"; ordered: boolean; items: InlineNode[][] }
  | { type: "table"; headers: InlineNode[][]; alignments: TableAlign[]; rows: InlineNode[][][] }
  | { type: "hr" };

const SAFE_URL_RE = /^(https?:\/\/|mailto:)/i;

export function isSafeUrl(url: string): boolean {
  return SAFE_URL_RE.test(url.trim());
}

/** Parse inline Markdown (code spans, links, bold, italic, strikethrough). */
export function parseInline(text: string): InlineNode[] {
  const nodes: InlineNode[] = [];
  let i = 0;
  let plain = "";

  const flushPlain = () => {
    if (plain) {
      nodes.push({ type: "text", text: plain });
      plain = "";
    }
  };

  while (i < text.length) {
    const ch = text[i];

    // Escaped punctuation: \* \[ \` etc.
    if (ch === "\\" && i + 1 < text.length && /[\\`*_{}[\]()#+\-.!~|]/.test(text[i + 1])) {
      plain += text[i + 1];
      i += 2;
      continue;
    }

    // Inline code: `...` (or ``...``)
    if (ch === "`") {
      let ticks = 1;
      while (i + ticks < text.length && text[i + ticks] === "`") {
        ticks++;
      }
      const fence = "`".repeat(ticks);
      const close = text.indexOf(fence, i + ticks);
      if (close !== -1) {
        flushPlain();
        let codeText = text.slice(i + ticks, close);
        // Strip single leading/trailing space if both present and non-empty (CommonMark rule)
        if (
          codeText.length >= 2 &&
          codeText.startsWith(" ") &&
          codeText.endsWith(" ") &&
          codeText.trim().length > 0
        ) {
          codeText = codeText.slice(1, -1);
        }
        nodes.push({ type: "code", text: codeText });
        i = close + ticks;
        continue;
      }
      plain += fence;
      i += ticks;
      continue;
    }

    // Link: [label](url)
    if (ch === "[") {
      const closeBracket = findMatchingBracket(text, i);
      if (closeBracket !== -1 && text[closeBracket + 1] === "(") {
        const closeParen = findClosingParen(text, closeBracket + 1);
        if (closeParen !== -1) {
          const rawLabel = text.slice(i + 1, closeBracket);
          const rawUrl = text.slice(closeBracket + 2, closeParen).trim();
          if (isSafeUrl(rawUrl)) {
            flushPlain();
            nodes.push({ type: "link", label: parseInline(rawLabel), href: rawUrl });
            i = closeParen + 1;
            continue;
          }
        }
      }
    }

    // Strikethrough: ~~text~~
    if (ch === "~" && text[i + 1] === "~") {
      const close = text.indexOf("~~", i + 2);
      if (close > i + 2) {
        flushPlain();
        nodes.push({ type: "strike", children: parseInline(text.slice(i + 2, close)) });
        i = close + 2;
        continue;
      }
    }

    // Bold+Italic: ***text*** or ___text___
    if ((ch === "*" || ch === "_") && text[i + 1] === ch && text[i + 2] === ch) {
      const delim = ch + ch + ch;
      const close = text.indexOf(delim, i + 3);
      if (close > i + 3) {
        flushPlain();
        nodes.push({
          type: "bold",
          children: [{ type: "italic", children: parseInline(text.slice(i + 3, close)) }],
        });
        i = close + 3;
        continue;
      }
    }

    // Bold: **text** or __text__
    if ((ch === "*" || ch === "_") && text[i + 1] === ch) {
      const delim = ch + ch;
      const prevChar = i > 0 ? text[i - 1] : "";
      const allowUnderscore = ch === "*" || !/[a-zA-Z0-9]/.test(prevChar);
      if (allowUnderscore) {
        const close = findClosingDelim(text, i + 2, delim, ch === "_");
        if (close > i + 2) {
          flushPlain();
          nodes.push({ type: "bold", children: parseInline(text.slice(i + 2, close)) });
          i = close + 2;
          continue;
        }
      }
    }

    // Italic: *text* or _text_
    if ((ch === "*" || ch === "_") && text[i + 1] !== ch && text[i + 1] !== " ") {
      const prevChar = i > 0 ? text[i - 1] : "";
      const allowUnderscore = ch === "*" || !/[a-zA-Z0-9]/.test(prevChar);
      if (allowUnderscore) {
        const close = findClosingDelim(text, i + 1, ch, ch === "_");
        if (close > i + 1 && text[close - 1] !== " ") {
          flushPlain();
          nodes.push({ type: "italic", children: parseInline(text.slice(i + 1, close)) });
          i = close + 1;
          continue;
        }
      }
    }

    plain += ch;
    i++;
  }

  flushPlain();
  return nodes;
}

function findMatchingBracket(text: string, openIdx: number): number {
  let depth = 0;
  for (let i = openIdx; i < text.length; i++) {
    if (text[i] === "\\") {
      i++;
      continue;
    }
    if (text[i] === "[") depth++;
    else if (text[i] === "]") {
      depth--;
      if (depth === 0) return i;
    }
  }
  return -1;
}

function findClosingParen(text: string, openIdx: number): number {
  let depth = 0;
  for (let i = openIdx; i < text.length; i++) {
    if (text[i] === "\\") {
      i++;
      continue;
    }
    if (text[i] === "(") depth++;
    else if (text[i] === ")") {
      depth--;
      if (depth === 0) return i;
    }
  }
  return -1;
}

function findClosingDelim(
  text: string,
  from: number,
  delim: string,
  requireBoundary: boolean
): number {
  let idx = from;
  while (idx < text.length) {
    const pos = text.indexOf(delim, idx);
    if (pos === -1) return -1;
    // Skip if preceded by backslash
    if (pos > 0 && text[pos - 1] === "\\") {
      idx = pos + 1;
      continue;
    }
    // For single-char delim, skip double-char runs like ** inside *...*
    if (
      delim.length === 1 &&
      (text[pos + 1] === delim || (pos > from && text[pos - 1] === delim))
    ) {
      idx = pos + 1;
      continue;
    }
    if (requireBoundary) {
      const after = pos + delim.length < text.length ? text[pos + delim.length] : "";
      if (/[a-zA-Z0-9]/.test(after)) {
        idx = pos + 1;
        continue;
      }
    }
    return pos;
  }
  return -1;
}

function splitTableRow(line: string): string[] {
  let trimmed = line.trim();
  if (trimmed.startsWith("|")) trimmed = trimmed.slice(1);
  if (trimmed.endsWith("|") && !trimmed.endsWith("\\|")) trimmed = trimmed.slice(0, -1);

  const cells: string[] = [];
  let current = "";
  let inCode = false;
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i];
    if (ch === "\\" && trimmed[i + 1] === "|") {
      current += "|";
      i++;
      continue;
    }
    if (ch === "`") {
      inCode = !inCode;
      current += ch;
      continue;
    }
    if (ch === "|" && !inCode) {
      cells.push(current.trim());
      current = "";
      continue;
    }
    current += ch;
  }
  cells.push(current.trim());
  return cells;
}

function parseTableSeparator(line: string): TableAlign[] | null {
  const trimmed = line.trim();
  if (!trimmed.includes("-")) return null;
  const cells = splitTableRow(trimmed);
  if (cells.length === 0) return null;
  const aligns: TableAlign[] = [];
  for (const cell of cells) {
    if (!/^:?-{3,}:?$/.test(cell)) return null;
    const left = cell.startsWith(":");
    const right = cell.endsWith(":");
    if (left && right) aligns.push("center");
    else if (right) aligns.push("right");
    else if (left) aligns.push("left");
    else aligns.push(null);
  }
  return aligns;
}

function isHr(line: string): boolean {
  return /^\s{0,3}([-*_])(?:\s*\1){2,}\s*$/.test(line);
}

function matchHeading(line: string): { level: 1 | 2 | 3 | 4 | 5 | 6; text: string } | null {
  const m = /^\s{0,3}(#{1,6})(?:\s+(.*))?$/.exec(line);
  if (!m) return null;
  const level = m[1].length as 1 | 2 | 3 | 4 | 5 | 6;
  const text = (m[2] ?? "").replace(/\s+#+\s*$/, "").trim();
  return { level, text };
}

function matchUl(line: string): string | null {
  const m = /^\s*[-*+]\s+(.*)$/.exec(line);
  return m ? m[1] : null;
}

function matchOl(line: string): string | null {
  const m = /^\s*\d+[.)]\s+(.*)$/.exec(line);
  return m ? m[1] : null;
}

function isBlockStart(lines: string[], idx: number): boolean {
  const line = lines[idx];
  if (/^\s*```/.test(line)) return true;
  if (matchHeading(line)) return true;
  if (isHr(line)) return true;
  if (/^\s*>\s?/.test(line)) return true;
  if (matchUl(line) !== null) return true;
  if (matchOl(line) !== null) return true;
  if (
    idx + 1 < lines.length &&
    line.includes("|") &&
    parseTableSeparator(lines[idx + 1]) !== null
  ) {
    return true;
  }
  return false;
}

/** Parse a Markdown document into block AST nodes. */
export function parseMarkdown(markdown: string): BlockNode[] {
  const lines = markdown.replace(/\r\n?/g, "\n").split("\n");
  const blocks: BlockNode[] = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];

    // Blank line
    if (!line.trim()) {
      i++;
      continue;
    }

    // Fenced code block (handles unclosed fences gracefully during streaming)
    const fenceMatch = /^\s*(`{3,})(.*)$/.exec(line);
    if (fenceMatch) {
      const fence = fenceMatch[1];
      const lang = fenceMatch[2].trim();
      const codeLines: string[] = [];
      i++;
      while (i < lines.length) {
        if (new RegExp("^\\s*" + fence + "\\s*$").test(lines[i])) {
          i++;
          break;
        }
        codeLines.push(lines[i]);
        i++;
      }
      blocks.push({ type: "code", lang, code: codeLines.join("\n") });
      continue;
    }

    // Heading
    const heading = matchHeading(line);
    if (heading) {
      blocks.push({ type: "heading", level: heading.level, children: parseInline(heading.text) });
      i++;
      continue;
    }

    // Horizontal rule
    if (isHr(line)) {
      blocks.push({ type: "hr" });
      i++;
      continue;
    }

    // Blockquote
    if (/^\s*>\s?/.test(line)) {
      const quoteLines: string[] = [];
      while (i < lines.length && /^\s*>\s?/.test(lines[i])) {
        quoteLines.push(lines[i].replace(/^\s*>\s?/, ""));
        i++;
      }
      blocks.push({ type: "blockquote", children: parseMarkdown(quoteLines.join("\n")) });
      continue;
    }

    // GFM Table
    if (i + 1 < lines.length && line.includes("|")) {
      const aligns = parseTableSeparator(lines[i + 1]);
      if (aligns) {
        const headerCells = splitTableRow(line);
        const colCount = Math.max(headerCells.length, aligns.length);
        const normalizedAligns: TableAlign[] = Array.from(
          { length: colCount },
          (_, c) => aligns[c] ?? null
        );
        const headers = Array.from({ length: colCount }, (_, c) =>
          parseInline(headerCells[c] ?? "")
        );
        const rows: InlineNode[][][] = [];
        i += 2;
        while (i < lines.length && lines[i].trim() && lines[i].includes("|")) {
          const rowCells = splitTableRow(lines[i]);
          rows.push(Array.from({ length: colCount }, (_, c) => parseInline(rowCells[c] ?? "")));
          i++;
        }
        blocks.push({ type: "table", headers, alignments: normalizedAligns, rows });
        continue;
      }
    }

    // Unordered list
    const ulItem = matchUl(line);
    if (ulItem !== null) {
      const items: InlineNode[][] = [];
      while (i < lines.length) {
        const item = matchUl(lines[i]);
        if (item === null) break;
        items.push(parseInline(item));
        i++;
      }
      blocks.push({ type: "list", ordered: false, items });
      continue;
    }

    // Ordered list
    const olItem = matchOl(line);
    if (olItem !== null) {
      const items: InlineNode[][] = [];
      while (i < lines.length) {
        const item = matchOl(lines[i]);
        if (item === null) break;
        items.push(parseInline(item));
        i++;
      }
      blocks.push({ type: "list", ordered: true, items });
      continue;
    }

    // Paragraph (preserve line breaks inside paragraphs)
    const paraLines: string[] = [];
    while (
      i < lines.length &&
      lines[i].trim() &&
      (paraLines.length === 0 || !isBlockStart(lines, i))
    ) {
      paraLines.push(lines[i]);
      i++;
    }
    const children: InlineNode[] = [];
    paraLines.forEach((pLine, idx) => {
      if (idx > 0) children.push({ type: "break" });
      children.push(...parseInline(pLine));
    });
    blocks.push({ type: "paragraph", children });
  }

  return blocks;
}
