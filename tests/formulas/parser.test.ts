import assert from "node:assert/strict";
import { describe, it } from "node:test";
import {
  evaluateFormula,
  expandRange,
  FormulaError,
  parseFormula,
  tokenize,
  type CellPrimitive,
} from "../../packages/engine/src/index.js";

const emptyResolver = (): CellPrimitive => null;

describe("formula tokenizer and parser", () => {
  it("respects operator precedence and parentheses", () => {
    assert.equal(evaluateFormula("1 + 2 * 3", emptyResolver), 7);
    assert.equal(evaluateFormula("(1 + 2) * 3", emptyResolver), 9);
    assert.equal(evaluateFormula("10 - 4 - 2", emptyResolver), 4);
    assert.equal(evaluateFormula("24 / 6 / 2", emptyResolver), 2);
    assert.equal(evaluateFormula("(8 + 2) * (5 - 2) / 3", emptyResolver), 10);
  });

  it("handles unary minus and unary plus", () => {
    assert.equal(evaluateFormula("-5", emptyResolver), -5);
    assert.equal(evaluateFormula("--5", emptyResolver), 5);
    assert.equal(evaluateFormula("-5 + 2", emptyResolver), -3);
    assert.equal(evaluateFormula("2 * -3", emptyResolver), -6);
    assert.equal(evaluateFormula("-(2 + 3) * 4", emptyResolver), -20);
    assert.equal(evaluateFormula("+7 - -3", emptyResolver), 10);
  });

  it("parses numbers, strings, and escaped quotes", () => {
    assert.equal(evaluateFormula("42.5", emptyResolver), 42.5);
    assert.equal(evaluateFormula(".5 + .25", emptyResolver), 0.75);
    assert.equal(evaluateFormula('"hello"', emptyResolver), "hello");
    assert.equal(evaluateFormula('"say ""hi"""', emptyResolver), 'say "hi"');

    const tokens = tokenize('1 + "A1"');
    assert.equal(tokens.length, 3);
    assert.equal(tokens[2].type, "string");
  });

  it("parses single cell refs and range refs in AST", () => {
    const cellAst = parseFormula("b12 + 1");
    assert.deepEqual(cellAst, {
      type: "binary",
      op: "+",
      left: { type: "cell", ref: "B12" },
      right: { type: "number", value: 1 },
    });

    const rangeAst = parseFormula("SUM(a1:b10)");
    assert.deepEqual(rangeAst, {
      type: "call",
      name: "SUM",
      args: [{ type: "range", start: "A1", end: "B10" }],
    });

    const bareRangeAst = parseFormula("a1:b2");
    assert.deepEqual(bareRangeAst, {
      type: "range",
      start: "A1",
      end: "B2",
    });
  });

  it("expands rectangular and reversed ranges", () => {
    const refs = expandRange("A1", "B10");
    assert.equal(refs.length, 20);
    assert.equal(refs[0], "A1");
    assert.equal(refs[1], "B1");
    assert.equal(refs[18], "A10");
    assert.equal(refs[19], "B10");

    assert.deepEqual(expandRange("B2", "A1"), ["A1", "B1", "A2", "B2"]);
  });

  it("evaluates functions over ranges and cells", () => {
    const values: Record<string, CellPrimitive> = {
      A1: 10,
      A2: 20,
      B1: 30,
      B2: "text",
    };
    const resolve = (ref: string): CellPrimitive => values[ref] ?? null;

    assert.equal(evaluateFormula("SUM(A1:B2)", resolve), 60);
    assert.equal(evaluateFormula("AVERAGE(A1:B2)", resolve), 20);
    assert.equal(evaluateFormula("MIN(A1:B1)", resolve), 10);
    assert.equal(evaluateFormula("MAX(A1:B1)", resolve), 30);
    assert.equal(evaluateFormula("COUNT(A1:B2)", resolve), 3);
    assert.equal(evaluateFormula("COUNTA(A1:B2)", resolve), 4);
  });

  it("surfaces #DIV/0!, #ERR!, #NAME?, and #VALUE! errors", () => {
    assert.throws(
      () => evaluateFormula("10 / 0", emptyResolver),
      (err: unknown) => err instanceof FormulaError && err.message === "#DIV/0!",
    );
    assert.throws(
      () => parseFormula("(1 + 2"),
      (err: unknown) => err instanceof FormulaError && err.message === "#ERR!",
    );
    assert.throws(
      () => evaluateFormula("UNKNOWN(1)", emptyResolver),
      (err: unknown) => err instanceof FormulaError && err.message === "#NAME?",
    );
    assert.throws(
      () => evaluateFormula('"abc" + 1', emptyResolver),
      (err: unknown) => err instanceof FormulaError && err.message === "#VALUE!",
    );
  });
});
