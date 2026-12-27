import assert from "node:assert/strict";
import { describe, it } from "node:test";
import {
  createInitialWorkbook,
  getActiveSheet,
  getCell,
  setCellRaw,
} from "../../packages/engine/src/index.js";

describe("core spreadsheet functions (SUM, AVERAGE, COUNT, COUNTA, MIN, MAX, IF)", () => {
  it("evaluates all 7 functions across single cells, ranges, and literals", () => {
    let wb = createInitialWorkbook();
    wb = setCellRaw(wb, "A1", "10");
    wb = setCellRaw(wb, "A2", "20");
    wb = setCellRaw(wb, "A3", "30");
    wb = setCellRaw(wb, "B1", "-5");

    wb = setCellRaw(wb, "C1", "=SUM(A1:A3, B1, 15)");
    wb = setCellRaw(wb, "C2", "=AVERAGE(A1:A3, 60)");
    wb = setCellRaw(wb, "C3", "=COUNT(A1:A3, B1, 100)");
    wb = setCellRaw(wb, "C4", "=COUNTA(A1:A3, B1)");
    wb = setCellRaw(wb, "C5", "=MIN(A1:A3, B1)");
    wb = setCellRaw(wb, "C6", "=MAX(A1:A3, B1, 50)");
    wb = setCellRaw(wb, "C7", '=IF(A2 > 15, "high", "low")');
    wb = setCellRaw(wb, "C8", '=IF(A1 = 99, "match", "miss")');

    const sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "C1")?.value, 70);
    assert.equal(getCell(sheet, "C2")?.value, 30);
    assert.equal(getCell(sheet, "C3")?.value, 5);
    assert.equal(getCell(sheet, "C4")?.value, 4);
    assert.equal(getCell(sheet, "C5")?.value, -5);
    assert.equal(getCell(sheet, "C6")?.value, 50);
    assert.equal(getCell(sheet, "C7")?.value, "high");
    assert.equal(getCell(sheet, "C8")?.value, "miss");
  });

  it("handles mixed types (numbers, strings, booleans, and empty cells)", () => {
    let wb = createInitialWorkbook();
    wb = setCellRaw(wb, "A1", "12");
    wb = setCellRaw(wb, "A2", "hello");
    wb = setCellRaw(wb, "A3", "true");
    // A4 left empty
    wb = setCellRaw(wb, "A5", "8");
    wb = setCellRaw(wb, "A6", "false");

    wb = setCellRaw(wb, "B1", "=SUM(A1:A6)");
    wb = setCellRaw(wb, "B2", "=AVERAGE(A1:A6)");
    wb = setCellRaw(wb, "B3", "=COUNT(A1:A6)");
    wb = setCellRaw(wb, "B4", "=COUNTA(A1:A6)");
    wb = setCellRaw(wb, "B5", "=MIN(A1:A6)");
    wb = setCellRaw(wb, "B6", "=MAX(A1:A6)");
    wb = setCellRaw(wb, "B7", '=IF(A3, "yes", "no")');
    wb = setCellRaw(wb, "B8", '=IF(A6, "yes", "no")');
    wb = setCellRaw(wb, "B9", '=IF(A4, "yes", "empty-is-false")');

    const sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "B1")?.value, 20);
    assert.equal(getCell(sheet, "B2")?.value, 10);
    assert.equal(getCell(sheet, "B3")?.value, 2);
    assert.equal(getCell(sheet, "B4")?.value, 5);
    assert.equal(getCell(sheet, "B5")?.value, 8);
    assert.equal(getCell(sheet, "B6")?.value, 12);
    assert.equal(getCell(sheet, "B7")?.value, "yes");
    assert.equal(getCell(sheet, "B8")?.value, "no");
    assert.equal(getCell(sheet, "B9")?.value, "empty-is-false");
  });

  it("evaluates nested function calls and short-circuits IF branches", () => {
    let wb = createInitialWorkbook();
    wb = setCellRaw(wb, "A1", "0");
    wb = setCellRaw(wb, "A2", "10");
    wb = setCellRaw(wb, "A3", "20");
    wb = setCellRaw(wb, "B1", "5");
    wb = setCellRaw(wb, "B2", "15");

    // IF short-circuits untaken branch (10 / A1 would be #DIV/0!)
    wb = setCellRaw(wb, "C1", "=IF(A1 = 0, 0, 10 / A1)");
    // Nested IF + aggregate functions
    wb = setCellRaw(
      wb,
      "C2",
      "=IF(SUM(A1:A3) > 25, AVERAGE(B1:B2), MIN(A2:A3))",
    );
    // Aggregate wrapping IF and other aggregates
    wb = setCellRaw(
      wb,
      "C3",
      "=SUM(IF(A2 < A3, MAX(A1:A3), 0), COUNT(B1:B2), MIN(A2, B1))",
    );
    // Nested IF inside IF
    wb = setCellRaw(
      wb,
      "C4",
      '=IF(A1 > 0, "positive", IF(MAX(B1:B2) >= 15, "nested-true", "nested-false"))',
    );

    const sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "C1")?.error, undefined);
    assert.equal(getCell(sheet, "C1")?.value, 0);
    assert.equal(getCell(sheet, "C2")?.value, 10);
    assert.equal(getCell(sheet, "C3")?.value, 27); // 20 + 2 + 5
    assert.equal(getCell(sheet, "C4")?.value, "nested-true");
  });

  it("produces and propagates #DIV/0!, #VALUE!, and #REF! errors", () => {
    let wb = createInitialWorkbook();
    // #DIV/0! from division and AVERAGE over non-numeric range
    wb = setCellRaw(wb, "A1", "text-only");
    wb = setCellRaw(wb, "A2", "=AVERAGE(A1:A1)");
    wb = setCellRaw(wb, "A3", "=SUM(A2, 5)");

    // #VALUE! from non-numeric arithmetic, invalid IF condition, and bare multi-cell range
    wb = setCellRaw(wb, "B1", "=A1 + 1");
    wb = setCellRaw(wb, "B2", "=IF(A1, 1, 2)");
    wb = setCellRaw(wb, "B3", "=A1:A2");
    wb = setCellRaw(wb, "B4", "=AVERAGE(B1, 10)");

    // #REF! from invalid range ref, out-of-bounds cell ref (50x26), and out-of-bounds range
    wb = setCellRaw(wb, "C1", "=SUM(A0:B2)");
    wb = setCellRaw(wb, "C2", "=A51");
    wb = setCellRaw(wb, "C3", "=AA1");
    wb = setCellRaw(wb, "C4", "=SUM(D1:AA2)");
    wb = setCellRaw(wb, "C5", "=IF(TRUE, C2, 0)");

    const sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "A2")?.error, "#DIV/0!");
    assert.equal(getCell(sheet, "A3")?.error, "#DIV/0!");

    assert.equal(getCell(sheet, "B1")?.error, "#VALUE!");
    assert.equal(getCell(sheet, "B2")?.error, "#VALUE!");
    assert.equal(getCell(sheet, "B3")?.error, "#VALUE!");
    assert.equal(getCell(sheet, "B4")?.error, "#VALUE!");

    assert.equal(getCell(sheet, "C1")?.error, "#REF!");
    assert.equal(getCell(sheet, "C2")?.error, "#REF!");
    assert.equal(getCell(sheet, "C3")?.error, "#REF!");
    assert.equal(getCell(sheet, "C4")?.error, "#REF!");
    assert.equal(getCell(sheet, "C5")?.error, "#REF!");

    // Fixing upstream A1 clears A2/A3/B1/B2 errors automatically
    wb = setCellRaw(wb, "A1", "4");
    const updated = getActiveSheet(wb);
    assert.equal(getCell(updated, "A2")?.error, undefined);
    assert.equal(getCell(updated, "A2")?.value, 4);
    assert.equal(getCell(updated, "A3")?.error, undefined);
    assert.equal(getCell(updated, "A3")?.value, 9);
    assert.equal(getCell(updated, "B1")?.error, undefined);
    assert.equal(getCell(updated, "B1")?.value, 5);
    assert.equal(getCell(updated, "B2")?.error, undefined);
    assert.equal(getCell(updated, "B2")?.value, 1);
  });
});
