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

export type ComparisonOp = "=" | "<>" | "!=" | "<" | "<=" | ">" | ">=";
export type ArithmeticOp = "+" | "-" | "*" | "/";

export type Token =
  | { type: "number"; value: number; pos: number }
  | { type: "string"; value: string; pos: number }
  | { type: "error"; value: string; pos: number }
  | { type: "ident"; value: string; pos: number }
  | { type: "quotedIdent"; value: string; pos: number }
  | { type: "op"; value: ArithmeticOp; pos: number }
  | { type: "cmp"; value: ComparisonOp; pos: number }
  | { type: "lparen"; pos: number }
  | { type: "rparen"; pos: number }
  | { type: "comma"; pos: number }
  | { type: "colon"; pos: number }
  | { type: "bang"; pos: number };

export type FormulaNode =
  | { type: "number"; value: number }
  | { type: "string"; value: string }
  | { type: "boolean"; value: boolean }
  | { type: "error"; message: string }
  | { type: "cell"; ref: string; sheet?: string }
  | { type: "range"; start: string; end: string; sheet?: string }
  | { type: "unary"; op: "+" | "-"; operand: FormulaNode }
  | {
      type: "binary";
      op: ArithmeticOp | ComparisonOp;
      left: FormulaNode;
      right: FormulaNode;
    }
  | { type: "call"; name: string; args: FormulaNode[] };

export class FormulaError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "FormulaError";
  }
}

const ERROR_LITERAL_RE = /^(#DIV\/0!|#VALUE!|#REF!|#NAME\?|#CYCLE!|#ERR!)/i;

export function tokenize(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;

  while (i < expr.length) {
    const ch = expr[i];

    if (/\s/.test(ch)) {
      i += 1;
      continue;
    }

    if (ch === "+" || ch === "-" || ch === "*" || ch === "/") {
      tokens.push({ type: "op", value: ch, pos: i });
      i += 1;
      continue;
    }

    if (ch === "<") {
      const next = expr[i + 1];
      if (next === ">") {
        tokens.push({ type: "cmp", value: "<>", pos: i });
        i += 2;
      } else if (next === "=") {
        tokens.push({ type: "cmp", value: "<=", pos: i });
        i += 2;
      } else {
        tokens.push({ type: "cmp", value: "<", pos: i });
        i += 1;
      }
      continue;
    }

    if (ch === ">") {
      if (expr[i + 1] === "=") {
        tokens.push({ type: "cmp", value: ">=", pos: i });
        i += 2;
      } else {
        tokens.push({ type: "cmp", value: ">", pos: i });
        i += 1;
      }
      continue;
    }

    if (ch === "!" && expr[i + 1] === "=") {
      tokens.push({ type: "cmp", value: "!=", pos: i });
      i += 2;
      continue;
    }

    if (ch === "=") {
      tokens.push({ type: "cmp", value: "=", pos: i });
      i += 1;
      continue;
    }

    if (ch === "(") {
      tokens.push({ type: "lparen", pos: i });
      i += 1;
      continue;
    }

    if (ch === ")") {
      tokens.push({ type: "rparen", pos: i });
      i += 1;
      continue;
    }

    if (ch === ",") {
      tokens.push({ type: "comma", pos: i });
      i += 1;
      continue;
    }

    if (ch === ":") {
      tokens.push({ type: "colon", pos: i });
      i += 1;
      continue;
    }

    if (ch === "!") {
      tokens.push({ type: "bang", pos: i });
      i += 1;
      continue;
    }

    if (ch === "'") {
      const startPos = i;
      i += 1;
      let name = "";
      let closed = false;
      while (i < expr.length) {
        if (expr[i] === "'") {
          if (expr[i + 1] === "'") {
            name += "'";
            i += 2;
          } else {
            closed = true;
            i += 1;
            break;
          }
        } else {
          name += expr[i];
          i += 1;
        }
      }
      if (!closed || name.length === 0) {
        throw new FormulaError("#ERR!");
      }
      tokens.push({ type: "quotedIdent", value: name, pos: startPos });
      continue;
    }

    if (ch === "#") {
      const errMatch = ERROR_LITERAL_RE.exec(expr.slice(i));
      if (!errMatch) {
        throw new FormulaError("#ERR!");
      }
      tokens.push({
        type: "error",
        value: errMatch[1].toUpperCase(),
        pos: i,
      });
      i += errMatch[1].length;
      continue;
    }

    if (ch === '"') {
      const startPos = i;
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
      tokens.push({ type: "string", value: str, pos: startPos });
      continue;
    }

    if (/\d/.test(ch) || (ch === "." && /\d/.test(expr[i + 1] ?? ""))) {
      const startPos = i;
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
      tokens.push({ type: "number", value: parsed, pos: startPos });
      continue;
    }

    if (/[A-Za-z_]/.test(ch)) {
      const startPos = i;
      let ident = "";
      while (i < expr.length && /[A-Za-z0-9_]/.test(expr[i])) {
        ident += expr[i];
        i += 1;
      }
      tokens.push({ type: "ident", value: ident, pos: startPos });
      continue;
    }

    throw new FormulaError("#ERR!");
  }

  return tokens;
}

export function expandRange(startRef: string, endRef: string): string[] {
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

class FormulaAstParser {
  private pos = 0;
  private readonly tokens: readonly Token[];

  constructor(tokens: readonly Token[]) {
    this.tokens = tokens;
  }

  parse(): FormulaNode {
    if (this.tokens.length === 0) {
      throw new FormulaError("#ERR!");
    }
    const expr = this.parseComparison();
    if (this.pos < this.tokens.length) {
      throw new FormulaError("#ERR!");
    }
    return expr;
  }

  private peek(offset = 0): Token | undefined {
    return this.tokens[this.pos + offset];
  }

  private consume(): Token {
    const token = this.tokens[this.pos];
    this.pos += 1;
    return token;
  }

  private parseComparison(): FormulaNode {
    let left = this.parseAddSub();
    while (true) {
      const next = this.peek();
      if (next?.type === "cmp") {
        this.consume();
        const right = this.parseAddSub();
        left = { type: "binary", op: next.value, left, right };
      } else {
        break;
      }
    }
    return left;
  }

  private parseAddSub(): FormulaNode {
    let left = this.parseMulDiv();
    while (true) {
      const next = this.peek();
      if (next?.type === "op" && (next.value === "+" || next.value === "-")) {
        this.consume();
        const right = this.parseMulDiv();
        left = { type: "binary", op: next.value, left, right };
      } else {
        break;
      }
    }
    return left;
  }

  private parseMulDiv(): FormulaNode {
    let left = this.parseUnary();
    while (true) {
      const next = this.peek();
      if (next?.type === "op" && (next.value === "*" || next.value === "/")) {
        this.consume();
        const right = this.parseUnary();
        left = { type: "binary", op: next.value, left, right };
      } else {
        break;
      }
    }
    return left;
  }

  private parseUnary(): FormulaNode {
    const next = this.peek();
    if (next?.type === "op" && (next.value === "+" || next.value === "-")) {
      this.consume();
      return {
        type: "unary",
        op: next.value,
        operand: this.parseUnary(),
      };
    }
    return this.parsePrimary();
  }

  private parsePrimary(): FormulaNode {
    const token = this.peek();
    if (!token) {
      throw new FormulaError("#ERR!");
    }

    if (token.type === "number") {
      this.consume();
      return { type: "number", value: token.value };
    }

    if (token.type === "string") {
      this.consume();
      return { type: "string", value: token.value };
    }

    if (token.type === "error") {
      this.consume();
      return { type: "error", message: token.value };
    }

    if (token.type === "lparen") {
      this.consume();
      const inner = this.parseComparison();
      if (this.peek()?.type !== "rparen") {
        throw new FormulaError("#ERR!");
      }
      this.consume();
      return inner;
    }

    if (token.type === "quotedIdent") {
      const sheetName = token.value;
      this.consume();
      if (this.peek()?.type !== "bang") {
        throw new FormulaError("#ERR!");
      }
      this.consume();
      return this.parseSheetQualifiedTarget(sheetName);
    }

    if (token.type === "ident") {
      const ident = token.value;
      const upper = ident.toUpperCase();
      this.consume();

      if (this.peek()?.type === "bang") {
        this.consume();
        return this.parseSheetQualifiedTarget(ident);
      }

      if (this.peek()?.type === "lparen") {
        return this.parseFunctionCall(upper);
      }

      if (this.peek()?.type === "colon") {
        this.consume();
        const endToken = this.peek();
        if (endToken?.type !== "ident") {
          throw new FormulaError("#REF!");
        }
        this.consume();
        const startCoord = parseCellRef(upper);
        const endCoord = parseCellRef(endToken.value);
        if (!startCoord || !endCoord) {
          throw new FormulaError("#REF!");
        }
        return {
          type: "range",
          start: toCellRef(startCoord.row, startCoord.col),
          end: toCellRef(endCoord.row, endCoord.col),
        };
      }

      if (upper === "TRUE") {
        return { type: "boolean", value: true };
      }
      if (upper === "FALSE") {
        return { type: "boolean", value: false };
      }

      const coord = parseCellRef(upper);
      if (coord) {
        return { type: "cell", ref: toCellRef(coord.row, coord.col) };
      }

      if (/^[A-Za-z]+\d+$/.test(upper)) {
        throw new FormulaError("#REF!");
      }

      throw new FormulaError("#NAME?");
    }

    throw new FormulaError("#ERR!");
  }

  private parseSheetQualifiedTarget(sheetName: string): FormulaNode {
    const startToken = this.peek();
    if (startToken?.type !== "ident") {
      throw new FormulaError("#REF!");
    }
    this.consume();

    const startCoord = parseCellRef(startToken.value);
    if (!startCoord) {
      throw new FormulaError("#REF!");
    }
    const startRef = toCellRef(startCoord.row, startCoord.col);

    if (this.peek()?.type === "colon") {
      this.consume();
      const endToken = this.peek();
      if (endToken?.type !== "ident") {
        throw new FormulaError("#REF!");
      }
      this.consume();
      const endCoord = parseCellRef(endToken.value);
      if (!endCoord) {
        throw new FormulaError("#REF!");
      }
      return {
        type: "range",
        sheet: sheetName,
        start: startRef,
        end: toCellRef(endCoord.row, endCoord.col),
      };
    }

    return {
      type: "cell",
      sheet: sheetName,
      ref: startRef,
    };
  }

  private parseFunctionCall(name: string): FormulaNode {
    this.consume(); // "("
    const args: FormulaNode[] = [];

    if (this.peek()?.type !== "rparen") {
      while (true) {
        args.push(this.parseComparison());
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

    return { type: "call", name, args };
  }
}

export function parseFormula(expr: string): FormulaNode {
  const tokens = tokenize(expr);
  return new FormulaAstParser(tokens).parse();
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
  const trimmed = val.trim();
  if (trimmed === "") {
    return 0;
  }
  const n = Number(trimmed);
  if (Number.isNaN(n)) {
    throw new FormulaError("#VALUE!");
  }
  return n;
}

function areEqual(left: CellPrimitive, right: CellPrimitive): boolean {
  if (left === right) {
    return true;
  }
  if (left === null) {
    return right === "" || right === 0 || right === false;
  }
  if (right === null) {
    return left === "" || left === 0 || left === false;
  }
  return false;
}

function compareValues(
  op: ComparisonOp,
  left: CellPrimitive,
  right: CellPrimitive,
): boolean {
  if (op === "=") {
    return areEqual(left, right);
  }
  if (op === "<>" || op === "!=") {
    return !areEqual(left, right);
  }

  if (typeof left === "string" && typeof right === "string") {
    switch (op) {
      case "<":
        return left < right;
      case "<=":
        return left <= right;
      case ">":
        return left > right;
      case ">=":
        return left >= right;
    }
  }

  const a = toNumber(left);
  const b = toNumber(right);
  switch (op) {
    case "<":
      return a < b;
    case "<=":
      return a <= b;
    case ">":
      return a > b;
    case ">=":
      return a >= b;
  }
}

function toConditionBoolean(val: CellPrimitive): boolean {
  if (typeof val === "boolean") {
    return val;
  }
  if (typeof val === "number") {
    return val !== 0;
  }
  if (val === null || val === "") {
    return false;
  }
  const lower = val.trim().toLowerCase();
  if (lower === "true") {
    return true;
  }
  if (lower === "false") {
    return false;
  }
  throw new FormulaError("#VALUE!");
}

export type CellRefResolver = (
  ref: string,
  sheetName?: string,
) => CellPrimitive;

export function evaluateFormulaAst(
  node: FormulaNode,
  resolveRef: CellRefResolver,
): CellPrimitive {
  switch (node.type) {
    case "number":
    case "string":
    case "boolean":
      return node.value;
    case "error":
      throw new FormulaError(node.message);
    case "cell":
      return resolveRef(node.ref, node.sheet);
    case "range": {
      const refs = expandRange(node.start, node.end);
      if (refs.length === 1) {
        return resolveRef(refs[0], node.sheet);
      }
      throw new FormulaError("#VALUE!");
    }
    case "unary": {
      const operandVal = toNumber(evaluateFormulaAst(node.operand, resolveRef));
      return node.op === "-" ? -operandVal : operandVal;
    }
    case "binary": {
      const left = evaluateFormulaAst(node.left, resolveRef);
      const right = evaluateFormulaAst(node.right, resolveRef);

      if (
        node.op === "=" ||
        node.op === "<>" ||
        node.op === "!=" ||
        node.op === "<" ||
        node.op === "<=" ||
        node.op === ">" ||
        node.op === ">="
      ) {
        return compareValues(node.op, left, right);
      }

      const leftVal = toNumber(left);
      const rightVal = toNumber(right);
      switch (node.op) {
        case "+":
          return leftVal + rightVal;
        case "-":
          return leftVal - rightVal;
        case "*":
          return leftVal * rightVal;
        case "/":
          if (rightVal === 0) {
            throw new FormulaError("#DIV/0!");
          }
          return leftVal / rightVal;
      }
      throw new FormulaError("#ERR!");
    }
    case "call": {
      if (node.name === "IF") {
        if (node.args.length < 2 || node.args.length > 3) {
          throw new FormulaError("#ERR!");
        }
        const condition = toConditionBoolean(
          evaluateFormulaAst(node.args[0], resolveRef),
        );
        if (condition) {
          return evaluateFormulaAst(node.args[1], resolveRef);
        }
        if (node.args.length === 3) {
          return evaluateFormulaAst(node.args[2], resolveRef);
        }
        return false;
      }

      if (node.args.length === 0) {
        throw new FormulaError("#ERR!");
      }

      const values: CellPrimitive[] = [];
      for (const arg of node.args) {
        if (arg.type === "range") {
          for (const ref of expandRange(arg.start, arg.end)) {
            values.push(resolveRef(ref, arg.sheet));
          }
        } else {
          values.push(evaluateFormulaAst(arg, resolveRef));
        }
      }

      const numericValues = values.filter(
        (v): v is number => typeof v === "number" && !Number.isNaN(v),
      );

      switch (node.name) {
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
          return numericValues.length === 0 ? 0 : Math.min(...numericValues);
        case "MAX":
          return numericValues.length === 0 ? 0 : Math.max(...numericValues);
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
          const digits =
            values.length === 2 ? Math.trunc(toNumber(values[1])) : 0;
          const factor = 10 ** digits;
          return Math.round(num * factor) / factor;
        }
        default:
          throw new FormulaError("#NAME?");
      }
    }
  }
}

export function evaluateFormula(
  expr: string,
  resolveRef: CellRefResolver,
): CellPrimitive {
  return evaluateFormulaAst(parseFormula(expr), resolveRef);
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

export function evaluateCellData(
  raw: string,
  resolveRef: CellRefResolver,
): CellData {
  if (!raw.startsWith("=")) {
    return {
      raw,
      value: parseLiteralValue(raw),
    };
  }

  try {
    const value = evaluateFormula(raw.slice(1), resolveRef);
    return { raw, value };
  } catch (err) {
    const message = err instanceof FormulaError ? err.message : "#ERR!";
    return { raw, value: null, error: message };
  }
}
