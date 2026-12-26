import type { CellData, CellPrimitive } from "./types.js";

export function colToLabel(col: number): string {
  let n = col + 1;
  let label = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    label = String.fromCharCode(65 + rem) + label;
    n = Math.floor((n - 1) / 26);
  }
  return label;
}

export function labelToCol(label: string): number | null {
  const normalized = label.trim().toUpperCase();
  if (!/^[A-Z]+$/.test(normalized)) {
    return null;
  }
  let col = 0;
  for (let i = 0; i < normalized.length; i += 1) {
    col = col * 26 + (normalized.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function toCellRef(row: number, col: number): string {
  return `${colToLabel(col)}${row + 1}`;
}

export function parseCellRef(ref: string): { row: number; col: number } | null {
  const match = /^([A-Za-z]+)([1-9]\d*)$/.exec(ref.trim());
  if (!match) {
    return null;
  }
  const col = labelToCol(match[1]);
  const row = Number.parseInt(match[2], 10) - 1;
  if (col === null || row < 0) {
    return null;
  }
  return { row, col };
}

type Token =
  | { type: "number"; value: number }
  | { type: "string"; value: string }
  | { type: "ident"; value: string }
  | { type: "op"; value: string }
  | { type: "lparen" }
  | { type: "rparen" }
  | { type: "comma" }
  | { type: "colon" };

class FormulaError extends Error {
  constructor(message: string) {
    super(message);
  }
}

function tokenize(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;

  while (i < expr.length) {
    const ch = expr[i];

    if (/\s/.test(ch)) {
      i += 1;
      continue;
    }

    if (ch === "+" || ch === "-" || ch === "*" || ch === "/") {
      tokens.push({ type: "op", value: ch });
      i += 1;
      continue;
    }

    if (ch === "(") {
      tokens.push({ type: "lparen" });
      i += 1;
      continue;
    }

    if (ch === ")") {
      tokens.push({ type: "rparen" });
      i += 1;
      continue;
    }

    if (ch === ",") {
      tokens.push({ type: "comma" });
      i += 1;
      continue;
    }

    if (ch === ":") {
      tokens.push({ type: "colon" });
      i += 1;
      continue;
    }

    if (ch === '"') {
      i += 1;
      let str = "";
      let closed = false;
      while (i < expr.length) {
        if (expr[i] === '"') {
          if (expr[i + 1] === '"') {
            str += '"';
            i += 2;
          } else {
            closed = true;
            i += 1;
            break;
          }
        } else {
          str += expr[i];
          i += 1;
        }
      }
      if (!closed) {
        throw new FormulaError("#ERR!");
      }
      tokens.push({ type: "string", value: str });
      continue;
    }

    if (/\d/.test(ch) || (ch === "." && /\d/.test(expr[i + 1] ?? ""))) {
      let numStr = "";
      let sawDot = false;
      while (i < expr.length) {
        const c = expr[i];
        if (/\d/.test(c)) {
          numStr += c;
          i += 1;
        } else if (c === "." && !sawDot) {
          sawDot = true;
          numStr += c;
          i += 1;
        } else {
          break;
        }
      }
      const parsed = Number(numStr);
      if (Number.isNaN(parsed)) {
        throw new FormulaError("#ERR!");
      }
      tokens.push({ type: "number", value: parsed });
      continue;
    }

    if (/[A-Za-z_]/.test(ch)) {
      let ident = "";
      while (i < expr.length && /[A-Za-z0-9_]/.test(expr[i])) {
        ident += expr[i];
        i += 1;
      }
      tokens.push({ type: "ident", value: ident });
      continue;
    }

    throw new FormulaError("#ERR!");
  }

  return tokens;
}

function toNumber(val: CellPrimitive): number {
  if (val === null || val === "") {
    return 0;
  }
  if (typeof val === "number") {
    return val;
  }
  if (typeof val === "boolean") {
    return val ? 1 : 0;
  }
  const n = Number(val);
  if (Number.isNaN(n)) {
    throw new FormulaError("#VALUE!");
  }
  return n;
}

function expandRange(startRef: string, endRef: string): string[] {
  const start = parseCellRef(startRef);
  const end = parseCellRef(endRef);
  if (!start || !end) {
    throw new FormulaError("#REF!");
  }
  const minRow = Math.min(start.row, end.row);
  const maxRow = Math.max(start.row, end.row);
  const minCol = Math.min(start.col, end.col);
  const maxCol = Math.max(start.col, end.col);

  const refs: string[] = [];
  for (let r = minRow; r <= maxRow; r += 1) {
    for (let c = minCol; c <= maxCol; c += 1) {
      refs.push(toCellRef(r, c));
    }
  }
  return refs;
}

class FormulaParser {
  private pos = 0;
  private readonly tokens: Token[];
  private readonly resolveRef: (ref: string) => CellPrimitive;

  constructor(tokens: Token[], resolveRef: (ref: string) => CellPrimitive) {
    this.tokens = tokens;
    this.resolveRef = resolveRef;
  }

  parse(): CellPrimitive {
    if (this.tokens.length === 0) {
      throw new FormulaError("#ERR!");
    }
    const result = this.parseAddSub();
    if (this.pos < this.tokens.length) {
      throw new FormulaError("#ERR!");
    }
    return result;
  }

  private peek(): Token | undefined {
    return this.tokens[this.pos];
  }

  private consume(): Token {
    const token = this.tokens[this.pos];
    this.pos += 1;
    return token;
  }

  private parseAddSub(): CellPrimitive {
    let left = this.parseMulDiv();
    while (true) {
      const next = this.peek();
      if (next?.type === "op" && (next.value === "+" || next.value === "-")) {
        this.consume();
        const right = this.parseMulDiv();
        const a = toNumber(left);
        const b = toNumber(right);
        left = next.value === "+" ? a + b : a - b;
      } else {
        break;
      }
    }
    return left;
  }

  private parseMulDiv(): CellPrimitive {
    let left = this.parseUnary();
    while (true) {
      const next = this.peek();
      if (next?.type === "op" && (next.value === "*" || next.value === "/")) {
        this.consume();
        const right = this.parseUnary();
        const a = toNumber(left);
        const b = toNumber(right);
        if (next.value === "/") {
          if (b === 0) {
            throw new FormulaError("#DIV/0!");
          }
          left = a / b;
        } else {
          left = a * b;
        }
      } else {
        break;
      }
    }
    return left;
  }

  private parseUnary(): CellPrimitive {
    const next = this.peek();
    if (next?.type === "op" && (next.value === "+" || next.value === "-")) {
      this.consume();
      const val = toNumber(this.parseUnary());
      return next.value === "-" ? -val : val;
    }
    return this.parsePrimary();
  }

  private parsePrimary(): CellPrimitive {
    const token = this.peek();
    if (!token) {
      throw new FormulaError("#ERR!");
    }

    if (token.type === "number" || token.type === "string") {
      this.consume();
      return token.value;
    }

    if (token.type === "lparen") {
      this.consume();
      const val = this.parseAddSub();
      if (this.peek()?.type !== "rparen") {
        throw new FormulaError("#ERR!");
      }
      this.consume();
      return val;
    }

    if (token.type === "ident") {
      this.consume();
      const upper = token.value.toUpperCase();

      if (this.peek()?.type === "lparen") {
        return this.parseFunctionCall(upper);
      }

      if (upper === "TRUE") {
        return true;
      }
      if (upper === "FALSE") {
        return false;
      }

      if (parseCellRef(upper)) {
        return this.resolveRef(upper);
      }

      throw new FormulaError("#NAME?");
    }

    throw new FormulaError("#ERR!");
  }

  private parseFunctionCall(name: string): CellPrimitive {
    this.consume(); // "("
    const values: CellPrimitive[] = [];

    if (this.peek()?.type !== "rparen") {
      while (true) {
        const current = this.peek();
        const nextAfter = this.tokens[this.pos + 1];
        if (current?.type === "ident" && nextAfter?.type === "colon") {
          const startIdent = current.value;
          this.consume();
          this.consume(); // ":"
          const endToken = this.peek();
          if (endToken?.type !== "ident") {
            throw new FormulaError("#REF!");
          }
          this.consume();
          const refs = expandRange(startIdent, endToken.value);
          for (const ref of refs) {
            values.push(this.resolveRef(ref));
          }
        } else {
          values.push(this.parseAddSub());
        }

        if (this.peek()?.type === "comma") {
          this.consume();
        } else {
          break;
        }
      }
    }

    if (this.peek()?.type !== "rparen") {
      throw new FormulaError("#ERR!");
    }
    this.consume();

    const numericValues = values.filter(
      (v): v is number => typeof v === "number" && !Number.isNaN(v),
    );

    switch (name) {
      case "SUM":
        return numericValues.reduce((acc, n) => acc + n, 0);
      case "AVERAGE":
      case "AVG":
        if (numericValues.length === 0) {
          throw new FormulaError("#DIV/0!");
        }
        return (
          numericValues.reduce((acc, n) => acc + n, 0) / numericValues.length
        );
      case "MIN":
        if (numericValues.length === 0) {
          return 0;
        }
        return Math.min(...numericValues);
      case "MAX":
        if (numericValues.length === 0) {
          return 0;
        }
        return Math.max(...numericValues);
      case "COUNT":
        return numericValues.length;
      case "COUNTA":
        return values.filter((v) => v !== null && v !== "").length;
      case "ABS":
        if (values.length !== 1) {
          throw new FormulaError("#ERR!");
        }
        return Math.abs(toNumber(values[0]));
      case "ROUND": {
        if (values.length < 1 || values.length > 2) {
          throw new FormulaError("#ERR!");
        }
        const num = toNumber(values[0]);
        const digits = values.length === 2 ? Math.trunc(toNumber(values[1])) : 0;
        const factor = 10 ** digits;
        return Math.round(num * factor) / factor;
      }
      default:
        throw new FormulaError("#NAME?");
    }
  }
}

export function parseLiteralValue(raw: string): CellPrimitive {
  if (raw === "") {
    return null;
  }
  const trimmed = raw.trim();
  if (trimmed !== "" && !Number.isNaN(Number(trimmed))) {
    return Number(trimmed);
  }
  const lower = trimmed.toLowerCase();
  if (lower === "true") {
    return true;
  }
  if (lower === "false") {
    return false;
  }
  return raw;
}

export function recalculateCells(
  rawCells: Record<string, CellData>,
): Record<string, CellData> {
  const evaluated = new Map<string, CellData>();
  const visiting = new Set<string>();

  const evalCell = (ref: string): CellData | undefined => {
    const existing = evaluated.get(ref);
    if (existing) {
      return existing;
    }

    const source = rawCells[ref];
    if (!source) {
      return undefined;
    }

    if (!source.raw.startsWith("=")) {
      const result: CellData = {
        raw: source.raw,
        value: parseLiteralValue(source.raw),
      };
      evaluated.set(ref, result);
      return result;
    }

    if (visiting.has(ref)) {
      return { raw: source.raw, value: null, error: "#CYCLE!" };
    }

    visiting.add(ref);
    try {
      const tokens = tokenize(source.raw.slice(1));
      const parser = new FormulaParser(tokens, (depRef) => {
        if (visiting.has(depRef)) {
          throw new FormulaError("#CYCLE!");
        }
        const dep = evalCell(depRef);
        if (!dep) {
          return null;
        }
        if (dep.error) {
          throw new FormulaError(dep.error);
        }
        return dep.value;
      });
      const value = parser.parse();
      const result: CellData = { raw: source.raw, value };
      evaluated.set(ref, result);
      return result;
    } catch (err) {
      const message = err instanceof FormulaError ? err.message : "#ERR!";
      const result: CellData = { raw: source.raw, value: null, error: message };
      evaluated.set(ref, result);
      return result;
    } finally {
      visiting.delete(ref);
    }
  };

  const nextCells: Record<string, CellData> = {};
  for (const ref of Object.keys(rawCells)) {
    const cell = evalCell(ref);
    if (cell) {
      nextCells[ref] = cell;
    }
  }
  return nextCells;
}
